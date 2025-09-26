VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS858 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8085
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14640
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8085
   ScaleWidth      =   14640
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraButtom 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "Frame4"
      Height          =   510
      Left            =   30
      TabIndex        =   4
      Top             =   6705
      Width           =   11805
      Begin VB.CommandButton cmdDelete 
         Caption         =   "ลบ"
         Height          =   375
         Left            =   2820
         TabIndex        =   7
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdEdit 
         Caption         =   "แก้ไข"
         Height          =   375
         Left            =   1410
         TabIndex        =   6
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdAdd 
         Caption         =   "เพิ่ม"
         Height          =   375
         Left            =   0
         TabIndex        =   5
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdSave 
         Caption         =   "บันทึก"
         Height          =   375
         Left            =   8910
         TabIndex        =   8
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10320
         TabIndex        =   10
         Top             =   0
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   375
         Left            =   10320
         TabIndex        =   9
         Top             =   -15
         Width           =   1335
      End
   End
   Begin VB.Frame FraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   30
      TabIndex        =   11
      Top             =   -90
      Width           =   11670
      Begin VB.Frame fraButton 
         BackColor       =   &H00FFFFFF&
         Height          =   1185
         Left            =   60
         TabIndex        =   12
         Top             =   5550
         Width           =   11500
         Begin VB.OptionButton optEndJN1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "สิ้นสุดจัดทำ จน.1"
            Height          =   585
            Left            =   7650
            TabIndex        =   2
            Top             =   120
            Width           =   2595
         End
         Begin VB.OptionButton optStartJN1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เริ่มจัดทำ จน.1"
            Height          =   585
            Left            =   5010
            TabIndex        =   1
            Top             =   120
            Value           =   -1  'True
            Width           =   2445
         End
         Begin EMS.SmartTextBox txtMark 
            Height          =   315
            Left            =   3510
            TabIndex        =   3
            Top             =   735
            Width           =   6765
            _ExtentX        =   11933
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "เริ่มจัดทำ จน.1 ประจำปีงบประมาณ 2553"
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
            Left            =   3510
            TabIndex        =   0
            Top             =   270
            Width           =   960
            _ExtentX        =   1693
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   9999
            MaxLength       =   4
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   "2553"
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
         Begin VB.Label lblBudgetYear 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ประจำปีงบประมาณ "
            ForeColor       =   &H00C00000&
            Height          =   330
            Left            =   2025
            TabIndex        =   14
            Top             =   315
            Width           =   1500
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ "
            ForeColor       =   &H00000000&
            Height          =   330
            Index           =   2
            Left            =   1980
            TabIndex        =   13
            Top             =   780
            Width           =   1500
         End
      End
      Begin GridEX20.GridEX GrdEX 
         Height          =   5370
         Left            =   75
         TabIndex        =   15
         Top             =   180
         Width           =   11500
         _ExtentX        =   20294
         _ExtentY        =   9472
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
         FormatStyle(1)  =   "frmEMSS858.frx":0000
         FormatStyle(2)  =   "frmEMSS858.frx":015C
         FormatStyle(3)  =   "frmEMSS858.frx":020C
         FormatStyle(4)  =   "frmEMSS858.frx":02C0
         FormatStyle(5)  =   "frmEMSS858.frx":0398
         FormatStyle(6)  =   "frmEMSS858.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmEMSS858.frx":0530
      End
   End
End
Attribute VB_Name = "frmEMSS858"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS858"
Private Const SCREEN_ID = "EMSS858"
Private Const TITLE_NAME = "เริ่ม / สิ้นสุด จัดทำบัญชีเครื่องจักรกลที่ควรจำหน่าย (จน.1)"
Private errcode As Long
Private mCArray As CgrdArray
Private mCGridEx As CGridEX
'KACHANBADIN 03/11/2553 : ลำดับข้อมูลในตาราง
Private Enum COL_GRID
   No = 0
   BUDGET_YEAR 'ปีงบประมาณ
   DISPLAY_BEGIN_FLAG 'แสดงสถานะเป็นภาษาไทย
   Remark 'หมายเหตุ
   CREATE_USER
   CREATE_DATETIME
   UPDATE_USER
   UPDATE_DATETIME
   BEGIN_FLAG 'สถานะในฐานข้อมูล Y/N
   COL_COUNT
End Enum

'KACHANBADIN 03/11/2553 : CONST สำหรับหน้านี้โดยเฉพาะ เผื่อมีการรวม CONST ไว้ที่COMMON~ ยกพวกนี้ไปไว้
Private Const CONST_START_JN1 = "เริ่มจัดทำ จน.1"
Private Const CONST_END_JN1 = "สิ้นสุดจัดทำ จน.1"
Private Const CONST_Y = "Y"
Private Const CONST_N = "N"

Private Type TypeMode
   Mode As Enum_ScrMode
End Type
Private mScreenMode As TypeMode
Private mOBJECT_CODE As String

Public Property Let gOBJECT_CODE(pData As String)
   mOBJECT_CODE = pData
End Property

Private Function ControlPermission() As Boolean
On Error GoTo ErrHandle
   Me.tag = mOBJECT_CODE
   cmdAdd.tag = gE8_CMD_ADD
   cmdEdit.tag = gE8_CMD_EDIT
   cmdDelete.tag = gE8_CMD_DELETE
'   Call SetTagPermission(Me, mOBJECT_CODE, True)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ControlPermission")
   Err.Raise gErrhandler.LastErrNo, "ControlPermission", gErrhandler.LastErrMsg
End Function

Private Sub cmdAdd_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
   Exit Sub
   End If
   mScreenMode.Mode = Add
   Call bSetUI(mScreenMode.Mode)
   mLock.UnlockUI
   txtYear.SetFocus
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub bSetUI(enScrMode As Enum_ScrMode)
   On Error GoTo ErrHandle
   Dim UI As control
   Select Case enScrMode
      Case Enum_ScrMode.Initial
      cmdSave.Visible = False
      cmdAdd.Visible = True
      cmdEdit.Visible = True
      cmdDelete.Visible = True
      
      If GrdEX.ItemCount > 0 Then
         cmdEdit.Visible = True
         cmdDelete.Visible = True
      Else
         cmdEdit.Visible = False
         cmdDelete.Visible = False
      End If
      
      If gUser.Org_Center = FLAG_Y Then
         cmdAdd.enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.enabled = cBoolTag(cmdEdit.tag)
         cmdDelete.enabled = cBoolTag(cmdDelete.tag)
      Else
         cmdAdd.enabled = False
         cmdEdit.enabled = False
         cmdDelete.enabled = False
      End If

      If GrdEX.ItemCount > 0 Then
         If CheckFlagOrgCenter Then
            cmdEdit.enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.enabled = cBoolTag(cmdDelete.tag)
            cmdEdit.Visible = True
            cmdDelete.Visible = True
         Else
            cmdEdit.enabled = False
            cmdDelete.enabled = False
            cmdEdit.Visible = True
            cmdDelete.Visible = True
         End If
      Else
         cmdEdit.enabled = False
         cmdDelete.enabled = False
      End If
      
         cmdSave.Visible = False
         cmdCancel.Visible = False
         cmdExit.Visible = True
         GrdEX.enabled = True
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               UI.Locked = True
               UI.TabStop = False
               UI.enabled = True
               UI.Text = ""
               UI.tag = ""
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = False
               UI.TabStop = False
               UI.value = 0
            End If
         Next
         
      Case Enum_ScrMode.Add
         cmdAdd.enabled = False
         cmdEdit.Visible = False
         cmdDelete.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         GrdEX.enabled = False
         optStartJN1.value = True

         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               UI.Locked = False
               UI.TabStop = True
               UI.enabled = True
               UI.Text = ""
               UI.tag = ""
            ElseIf TypeOf UI Is OptionButton Then
               UI.enabled = True
               UI.TabStop = True
               UI.value = 0
               optStartJN1.value = True
               If UI.Name = optEndJN1.Name Then
                  UI.enabled = False
               End If
            End If
         Next
      Case Enum_ScrMode.Edit
         cmdAdd.Visible = False
         cmdEdit.enabled = False
         cmdDelete.Visible = False
         cmdSave.Visible = True
         cmdCancel.Visible = True
         cmdExit.Visible = False
         GrdEX.enabled = False
         For Each UI In Controls
            If TypeOf UI Is SmartTextBox Then
               If UI.Name = txtYear.Name Then
                  UI.Locked = True
                  UI.enabled = False
                  UI.TabStop = False
               Else
                  UI.Locked = False
                  UI.TabStop = True
                  UI.enabled = True
               End If
            Else
               If TypeOf UI Is OptionButton Then
                  UI.enabled = True
                  UI.TabStop = True
               End If
            End If
         Next
End Select
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "bSetUI")
   Err.Raise gErrhandler.LastErrNo, "bSetUI", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
   Call FillData
   mLock.UnlockUI
   If GrdEX.enabled Then GrdEX.SetFocus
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
   Dim iRow As Long
   If GrdEX.Row > 0 Then
      If mCArray.ItemCount > 0 Then
         If MsgBox(GetMsg(Delete_Data_Confirm, " ปีงบประมาณ "), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
            If Not Delete_ToDB Then GoTo BEFORE_EXIT
               If Not LoadData(errcode) Then Call SET_ENABLE_UI(False, cmdExit.Name):    GoTo BEFORE_EXIT
               mScreenMode.Mode = Initial
               Call bSetUI(mScreenMode.Mode)
      End If
      Call FillData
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMode.Mode = Edit
   Call FillData
   Call bSetUI(mScreenMode.Mode)
   mLock.UnlockUI
   txtMark.SetFocus
BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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

'KACHANBADIN 03/11/2553 : ปุ่มสำหรับบันทึกข้อมูลแยก 2 กรณี Add/Edit
Private Sub cmdSave_Click()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim blnAdd As Boolean
   Dim sYear As String
   Dim sSequnce As String
   If mScreenMode.Mode = Add Then
      blnAdd = True
      sYear = Trim$(txtYear.Text)
   Else
      blnAdd = False
      sYear = Trim$(mCArray.data(GrdEX.RowIndex(GrdEX.Row), COL_GRID.BUDGET_YEAR))
   End If
   If Not ValidateData Then GoTo BEFORE_EXIT
   If blnAdd Then
      If Not Insert_ToDB Then GoTo BEFORE_EXIT
   Else
      If Not Update_ToDB Then GoTo BEFORE_EXIT
   End If
   If Not LoadData(errcode) Then Call SET_ENABLE_UI(False, cmdExit.Name):    GoTo BEFORE_EXIT
   mScreenMode.Mode = Initial
   Call bSetUI(mScreenMode.Mode)
   Call Set_Focus_Grid(sYear)
   Call FillData
   Call Chk_Enable_Cmd
   mLock.UnlockUI
   If GrdEX.enabled Then GrdEX.SetFocus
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

Private Sub Form_Activate()
   On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim PageTitel As String
   PageTitel = TITLE_NAME
   If gCurrBudgetEquipType = gConst_IN_BUDGET Then
      PageTitel = "เริ่ม / สิ้นสุด จัดทำบัญชีเครื่องจักรกลที่ควรจำหน่าย"
      optStartJN1.Caption = "เริ่มจัดทำบัญชีเครื่องจักรกลที่ควรจำหน่าย"
      optEndJN1.Caption = "สิ้นสุดจัดทำบัญชีเครื่องจักรกลที่ควรจำหน่าย"
   End If
   frmMain.lblScreenName.Caption = PageTitel
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   Call FillData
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
   Set frmEMSS858 = Nothing
   Call ShowMainMenu(True)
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mScreenMode.Mode = Initial
   '!!! Must Call ControlPermission Before InitForm_Stype !!!
   Call ControlPermission
   Call InitForm_Style(Me, True, True, True)
'   Me.optStartJN1.BackColor = &HD1F1F0
'   Me.optEndJN1.BackColor = &HD1F1F0
   Call bSetUI(mScreenMode.Mode)
   Call InitGrid
 '  Call InitForm_Style(Me, True, True, True) 'KACHANBADIN 03/11/2553 : ละไว้เพราะเวลา setstyle  opt เป็นสีขาว
   fraButton.BackColor = COLOR_TAB_PANEL
   optStartJN1.BackColor = COLOR_TAB_PANEL
   optEndJN1.BackColor = COLOR_TAB_PANEL
   
   If Not LoadData(errcode) Then
      Call SET_ENABLE_UI(False, cmdExit.Name)
   Else
      GoTo BEFORE_EXIT
   End If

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

Private Function LoadData(ByRef errcode As Long) As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData() As String
   Dim i As Long
   'KACHANBADIN 03/11/2553 : ข้อมูลสำหรับเก็บลง pipe
   Dim out_BUDGET_YEAR As String
   Dim out_BEGIN_FLAG As String
   Dim out_REMARK As String
   Dim out_CREATE_USER As String
   Dim out_CREATE_DATETIME As String
   Dim out_UPDATE_USER As String
   Dim out_UPDATE_DATETIME As String
   
   'KACHANBADIN 03/11/2553 : ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_BUDGET_YEAR As Long
   Dim lng_BEGIN_FLAG As Long
   Dim lng_REMARK As Long
   Dim lng_CREATE_USER As Long
   Dim lng_CREATE_DATETIME As Long
   Dim lng_UPDATE_USER As Long
   Dim lng_UPDATE_DATETIME As Long
   Dim blnEOF As Boolean
   LoadData = True
   mCArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "E8_LstBeginJN1", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'   If Not modMain.SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   out_BUDGET_YEAR = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   out_BEGIN_FLAG = SASDGetValue(gSaSc, rcode, "BEGIN_FLAG")
   out_REMARK = SASDGetValue(gSaSc, rcode, "REMARK")
   out_CREATE_USER = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   out_CREATE_DATETIME = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   out_UPDATE_USER = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   out_UPDATE_DATETIME = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   ReDim pData(COL_GRID.COL_COUNT - 1) As String
   lng_BUDGET_YEAR = 1
   lng_BEGIN_FLAG = 1
   lng_REMARK = 1
   lng_CREATE_USER = 1
   lng_CREATE_DATETIME = 1
   lng_UPDATE_USER = 1
   lng_UPDATE_DATETIME = 1
   For i = 1 To Rowcount
      pData(COL_GRID.No) = i
      pData(COL_GRID.BUDGET_YEAR) = Trim$(GetParam(out_BUDGET_YEAR, lng_BUDGET_YEAR, blnEOF))
      pData(COL_GRID.BEGIN_FLAG) = Trim$(GetParam(out_BEGIN_FLAG, lng_BEGIN_FLAG, blnEOF))
      If Trim$(pData(COL_GRID.BEGIN_FLAG)) = CONST_Y Then
         pData(COL_GRID.DISPLAY_BEGIN_FLAG) = CONST_START_JN1
         If gCurrBudgetEquipType = gConst_IN_BUDGET Then
            pData(COL_GRID.DISPLAY_BEGIN_FLAG) = "เริ่มจัดทำบัญชีฯ"
         End If
      ElseIf Trim$(pData(COL_GRID.BEGIN_FLAG)) = CONST_N Then
         pData(COL_GRID.DISPLAY_BEGIN_FLAG) = CONST_END_JN1
         If gCurrBudgetEquipType = gConst_IN_BUDGET Then
            pData(COL_GRID.DISPLAY_BEGIN_FLAG) = "สิ้นสุดจัดทำบัญชีฯ"
         End If
      Else
      
         'KACHANBADIN 03/11/2553 : MsgBox Another case
      End If
      pData(COL_GRID.Remark) = Trim$(GetParam(out_REMARK, lng_REMARK, blnEOF))
      pData(COL_GRID.CREATE_USER) = Trim$(GetParam(out_CREATE_USER, lng_CREATE_USER, blnEOF))
      pData(COL_GRID.CREATE_DATETIME) = Trim$(GetParam(out_CREATE_DATETIME, lng_CREATE_DATETIME, blnEOF))
      pData(COL_GRID.UPDATE_USER) = Trim$(GetParam(out_UPDATE_USER, lng_UPDATE_USER, blnEOF))
      pData(COL_GRID.UPDATE_DATETIME) = Trim$(GetParam(out_UPDATE_DATETIME, lng_UPDATE_DATETIME, blnEOF))
      pData(COL_GRID.CREATE_DATETIME) = ThaiDate(pData(COL_GRID.CREATE_DATETIME))
      pData(COL_GRID.UPDATE_DATETIME) = ThaiDate(pData(COL_GRID.UPDATE_DATETIME))
      mCArray.Add pData
   Next i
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

Private Sub InitGrid()
   On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Call Grid_Init_Default(GrdEX, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 2, jgexAlignCenter)
   
   If gCurrBudgetEquipType = gConst_IN_BUDGET Then
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะบัญชีเครื่องจักรกลที่ควรจำหน่าย", 5, jgexAlignCenter)
   Else
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   End If

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   m_TotalWidth = 17
   Call CrateGrid(GrdEX, m_GXColumns, m_TotalWidth)
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Call mCArray.init(COL_GRID.COL_COUNT)
   Call mCGridEx.InitObject(GrdEX, mCArray, , False)
   mCGridEx.ColumnFormat(COL_GRID.No + 1) = cfNumeric
   mCGridEx.ColumnFormat(COL_GRID.BUDGET_YEAR + 1) = cfNone
   mCGridEx.ColumnFormat(COL_GRID.BEGIN_FLAG + 1) = cfNumber
   mCGridEx.ColumnFormat(COL_GRID.Remark + 1) = cfNone
   mCGridEx.ColumnFormat(COL_GRID.CREATE_USER + 1) = cfNone
   mCGridEx.ColumnFormat(COL_GRID.CREATE_DATETIME + 1) = cfNone
   mCGridEx.ColumnFormat(COL_GRID.UPDATE_USER + 1) = cfNone
   mCGridEx.ColumnFormat(COL_GRID.UPDATE_DATETIME + 1) = cfNone
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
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
   Call gErrhandler.LogError(MODULE_NAME, "GrdEx_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillData()
   On Error GoTo ErrHandle
   Dim status_flag As String
   If mCArray.ItemCount > 0 Then
      If mScreenMode.Mode = Initial Then
        txtYear.Text = mCArray.data(GrdEX.RowIndex(GrdEX.Row), COL_GRID.BUDGET_YEAR)
        status_flag = mCArray.data(GrdEX.RowIndex(GrdEX.Row), COL_GRID.BEGIN_FLAG)
        If status_flag = CONST_Y Then
         optStartJN1.value = True
         If gUser.Org_Center = FLAG_Y Then
            cmdDelete.enabled = cBoolTag(cmdDelete.tag)
         End If
        ElseIf status_flag = CONST_N Then
         optEndJN1.value = True
         cmdDelete.enabled = False
        Else
         optStartJN1.value = False
         optEndJN1.value = False
         cmdDelete.enabled = False
        End If
        txtMark.Text = mCArray.data(GrdEX.RowIndex(GrdEX.Row), COL_GRID.Remark)
      End If
      cmdDelete.Visible = True
      cmdEdit.Visible = True
   Else
      cmdDelete.Visible = False
      cmdEdit.Visible = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Function Insert_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sYear As String
   Dim sFlag As String
   Dim sCheck As String
   Dim sMark As String
   Dim sData As String
   Dim lRetCode As Long
   Insert_ToDB = False
   sYear = Trim$(txtYear.Text)
   If optStartJN1.value Then
      sFlag = CONST_Y
   ElseIf optEndJN1.value Then
      sFlag = CONST_N
   Else
      ''KACHANBADIN 03/11/2553 :*เคสนอกเหนือจากกรณั เริ่ม และ สิ้นสุด
   End If
   sMark = Trim$(txtMark.Text)
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BEGIN_FLAG", sFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   '*'KACHANBADIN 03/11/2553 : CALL E8_InsBeginJN1
   If Not modUtil.CallService(gSaSc, "E8_InsBeginJN1", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Insert_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Insert_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Insert_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Update_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sYear As String
   Dim sFlag As String
   Dim sBeforeFlag As String
   Dim sCheck As String
   Dim sMark As String
   Dim sData As String
   Dim mServiceName As String
   Update_ToDB = False
   sYear = Trim$(txtYear.Text)
   If optStartJN1.value Then
      sFlag = CONST_Y
   ElseIf optEndJN1.value Then
      sFlag = CONST_N
   Else
      '*'KACHANBADIN 03/11/2553 :เคสนอกเหนือจากกรณั เริ่ม และ สิ้นสุด จัดทำ จน.1
   End If
   sBeforeFlag = mCArray.data(GrdEX.RowIndex(GrdEX.Row), COL_GRID.BEGIN_FLAG)
   sMark = Trim$(txtMark.Text)
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BEGIN_FLAG", sFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   '*'KACHANBADIN 03/11/2553 : CALL E8_UpdBeginJN1
   If optEndJN1.value = True And sBeforeFlag = CONST_Y Then
      mServiceName = "E8_EqStatusStrikeBack"
      If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   Else
      mServiceName = "E8_UpdBeginJN1"
   End If
   
   If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Update_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Update_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Update_ToDB", gErrhandler.LastErrMsg
End Function

Private Function Delete_ToDB() As Boolean
   On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim sYear  As String
   Dim sData As String
   Delete_ToDB = False
   sYear = Trim$(txtYear.Text)
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sYear) Then GoTo BEFORE_EXIT
   '*'KACHANBADIN 03/11/2553 : CALL E8_DelBeginJN1
   If Not modUtil.CallService(gSaSc, "E8_DelBeginJN1", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not modUtil.SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Delete_ToDB = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "Delete_ToDB")
   Err.Raise gErrhandler.LastErrNo, "Delete_ToDB", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
   On Error GoTo ErrHandle
   ValidateData = False
   '*'KACHANBADIN 03/11/2553 : VALIDATE BUDGET_YEAR,BEGIN_FLAG
   'BUDGET_YEAR
   If mScreenMode.Mode = Add Then
      If Trim$(txtYear.Text) = "" Then
         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "ปีงบประมาณ", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtYear.SetFocus
         GoTo BEFORE_EXIT
      Else
         If Not IsNumeric(txtYear.Text) Or Len(txtYear.Text) <> 4 Then
            Call GetResMsg(0, GetMsg(Invalid_Data, "ประจำปีงบประมาณ", " [YYYY]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            txtYear.SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   'BEGIN_FLAG
   If optStartJN1 <> True And optEndJN1 <> True Then
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "เลือกสถานะจัดทำ จน.1", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      optStartJN1.SetFocus
      optStartJN1.value = True
      GoTo BEFORE_EXIT
   End If
   If mScreenMode.Mode = Add Then
      If Check_Dup(Trim$(txtYear.Text)) Then
         mLock.UnlockUI
         txtYear.SetFocus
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

Private Function Check_Dup(ByVal sYear As String) As Boolean
   On Error GoTo ErrHandle
   Dim i As Long
   Check_Dup = False
   '*'KACHANBADIN 03/11/2553 : CHECK DUP ไม่ต้อง QUERY
   For i = 1 To mCArray.ItemCount
      If sYear = Trim$(mCArray.data(i, COL_GRID.BUDGET_YEAR)) Then
         Call GetResMsg(0, GetMsg(Duplicate_Data, "ปีงบประมาณ", " [99]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         Check_Dup = True
      End If
   Next
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Dup")
   Err.Raise gErrhandler.LastErrNo, "Check_Dup", gErrhandler.LastErrMsg
End Function

Private Sub SET_ENABLE_UI(ByVal pBlnEnabled As Boolean, Optional ByVal pNameNotEnabled As String)
   On Error GoTo ErrHandle
   Dim UI As control
   If Me Is Nothing Then GoTo BEFORE_EXIT
   For Each UI In Controls
      If TypeOf UI Is SmartTextBox Then
         UI.enabled = pBlnEnabled
      ElseIf TypeOf UI Is CommandButton Then
         If Trim$(pNameNotEnabled) = UI.Name Then
            UI.enabled = Not pBlnEnabled
         Else
            UI.enabled = pBlnEnabled
         End If
      ElseIf TypeOf UI Is CheckBox Then
         UI.enabled = pBlnEnabled
      ElseIf TypeOf UI Is OptionButton Then
         UI.enabled = pBlnEnabled
      ElseIf TypeOf UI Is GridEX Then
         UI.enabled = pBlnEnabled
      End If
   Next
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SET_ENABLE_UI")
   Err.Raise gErrhandler.LastErrNo, "SET_ENABLE_UI", gErrhandler.LastErrMsg
End Sub

Private Sub Set_Focus_Grid(ByVal sYear As String)
   On Error GoTo ErrHandle
   Dim i As Long
   '*'KACHANBADIN 03/11/2553 : FOCUS GRID
   For i = 1 To mCArray.ItemCount
      If sYear = Trim$(mCArray.data(i, COL_GRID.BUDGET_YEAR)) Then
         GrdEX.Row = i
         Exit For
      End If
   Next
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_Focus_Grid")
   Err.Raise gErrhandler.LastErrNo, "Set_Focus_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub Chk_Enable_Cmd()
   On Error GoTo ErrHandle
   If GrdEX.ItemCount > 0 Then
      If CheckFlagOrgCenter Then
         cmdEdit.enabled = cBoolTag(cmdEdit.tag)
         cmdDelete.enabled = cBoolTag(cmdDelete.tag)
      Else
         cmdAdd.enabled = False
         cmdEdit.enabled = False
         cmdDelete.enabled = False
      End If
   Else
      If Not CheckFlagOrgCenter Then
         cmdAdd.enabled = False
      End If
      cmdEdit.enabled = False
      cmdDelete.enabled = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Chk_Enable_Cmd")
   Err.Raise gErrhandler.LastErrNo, "Chk_Enable_Cmd", gErrhandler.LastErrMsg
End Sub

