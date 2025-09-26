VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS431 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   6900
   ClientLeft      =   465
   ClientTop       =   1290
   ClientWidth     =   11655
   LinkTopic       =   "Form1"
   ScaleHeight     =   6900
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmd432 
      Caption         =   "แก้ไขกำหนดซ่อม"
      Height          =   300
      Left            =   1980
      TabIndex        =   17
      Top             =   6600
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   855
      Left            =   60
      TabIndex        =   11
      Top             =   0
      Width           =   11535
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   255
         Left            =   1980
         TabIndex        =   16
         Top             =   540
         Width           =   5175
         Begin VB.OptionButton opt1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เครื่องจักรกลมีมิเตอร์"
            Height          =   255
            Left            =   0
            TabIndex        =   4
            Top             =   0
            Width           =   1875
         End
         Begin VB.OptionButton opt2 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เครื่องจักรกลขนาดเล็ก"
            Height          =   255
            Left            =   1920
            TabIndex        =   5
            Top             =   0
            Width           =   2055
         End
         Begin VB.OptionButton opt3 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยานพาหนะ"
            Height          =   255
            Left            =   3960
            TabIndex        =   6
            Top             =   0
            Width           =   1155
         End
      End
      Begin VB.CommandButton cmdLock 
         Caption         =   "แสดงข้อมูล"
         Height          =   300
         Left            =   7440
         TabIndex        =   7
         Top             =   480
         Width           =   1755
      End
      Begin VB.CommandButton cmdFrom 
         Caption         =   "..."
         Height          =   300
         Left            =   2820
         TabIndex        =   1
         Top             =   180
         Width           =   300
      End
      Begin EMS.SmartTextBox txtPercent 
         Height          =   315
         Left            =   9390
         TabIndex        =   3
         Top             =   180
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   5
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
      Begin EMS.SmartTextBox txtFromDesc 
         Height          =   315
         Left            =   3180
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   180
         Width           =   3765
         _ExtentX        =   6641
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Left            =   1980
         TabIndex        =   0
         Top             =   180
         Width           =   795
         _ExtentX        =   1402
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ชนิดเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   480
         TabIndex        =   15
         Top             =   540
         Width           =   1455
      End
      Begin VB.Label lblFrom 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกลผู้เช่า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   315
         TabIndex        =   14
         Top             =   180
         Width           =   1620
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ระยะที่ใกล้ครบกำหนดการซ่อม"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   7170
         TabIndex        =   13
         Top             =   180
         Width           =   2115
      End
      Begin VB.Label lblUnit 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชั่วโมง"
         Height          =   195
         Left            =   10230
         TabIndex        =   12
         Top             =   180
         Width           =   450
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   10
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton cmd608 
      Caption         =   "จัดทำรายงานขอซ่อม"
      Height          =   300
      Left            =   120
      TabIndex        =   9
      Top             =   6600
      Width           =   1815
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5595
      Left            =   120
      TabIndex        =   8
      Top             =   900
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   9869
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS431.frx":0000
      FormatStyle(2)  =   "frmEMSS431.frx":015C
      FormatStyle(3)  =   "frmEMSS431.frx":020C
      FormatStyle(4)  =   "frmEMSS431.frx":02C0
      FormatStyle(5)  =   "frmEMSS431.frx":0398
      FormatStyle(6)  =   "frmEMSS431.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS431.frx":0530
   End
End
Attribute VB_Name = "frmEMSS431"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS431"
Private Const FORM_TITLE = "ตรวจสอบเครื่องจักรกลที่ใกล้ครบกำหนดซ่อมบำรุง"
Private mLock As New clsLockUI
Private Const SCREEN_ID = "EMSS431"

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private pCArray As CgrdArray

Private MainMode As Enum_ScrMode

Private Const CONST_COL_COUNT = 15
Private Const CONST_SELECT = 0
Private Const CONST_NUMBER = 1
Private Const CONST_DOH_NO = 2
Private Const CONST_EQ_SYSTEM_CODE = 3
Private Const CONST_EQ_SYSTEM_NAME = 4
Private Const CONST_NEXT_METER = 5
Private Const CONST_METER_LAST_T = 6
Private Const CONST_ORG_CODE_SCODE_OWNER = 7
Private Const CONST_ORG_ID_OWNER = 8
Private Const CONST_DOH_ID = 9
Private Const CONST_EQUIP_NAME = 10
Private Const CONST_EQ_SYSTEM_ID = 11
Private Const CONST_METER_LAST_D = 12
Private Const CONST_ORG_CODE_SCODE_RENT = 13
Private Const CONST_ORG_ID_RENT = 14

Private Const CONST_REPAIR_COL_COUNT = 6
Private Const CONST_REPAIR_NUMBER = 0
Private Const CONST_REPAIR_DESC = 1
Private Const CONST_REPAIR_EQ_SYSTEM_ID = 2
Private Const CONST_REPAIR_EQ_SYSTEM_CODE = 3
Private Const CONST_REPAIR_EQ_SYSTEM_NAME = 4
Private Const CONST_REPAIR_ESTIMATE_EXPENSE = 5

Private Const CONST_SP_ID_VOL1 = 1     '**** เครื่องจักรกลมีมิเตอร์
Private Const CONST_SP_ID_VOL2 = 2     '**** เครื่องจักรกลขนาดเล็ก
Private Const CONST_SP_ID_VOL3 = 3     '**** ยานพาหนะ

Private mRENT_ORG_ID As String
Private mCheckClick As Boolean
Private pDoh_no As String

Private Sub cmd432_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmEMSS432.show vbModal
   Unload frmEMSS432
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd432_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmd608_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mRENT_ORG_ID <> gUser.ORG_ID Then
      MsgBox GetMsg(Invalid_Data, "หน่วยงานผู้เช่า"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If mskOrgCode.enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If

   If Not CheckDoh_id Then    '***** check หมายเลขเครื่องจักรกล
      GoTo BEFORE_EXIT:
   End If
   
   If Not CheckPermissionDoh_No Then      '**** check ว่ามีสิทธิ์ในการจัดทำรายงานซ่อมหรือไม่
      GoTo BEFORE_EXIT:
   End If
   
   pCArray.Clear
   
   Call CreateData
   frmEMSS421.PassData = True
   frmEMSS421.Org_ID431 = mRENT_ORG_ID
   frmEMSS421.Org_No431 = mskOrgCode.Text
   frmEMSS421.Doh_No431 = pDoh_no
   frmEMSS421.ReportArray = pCArray
   Call Openform_Child(frmEMSS421, , True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd608_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFrom_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim strOrgCode As String
   Dim Frm As frmEMSS815
   Set Frm = New frmEMSS815

   Frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   Frm.gService_Type = gOrgLevel.Region
   Frm.gSCREEN_ID = "frmEMSS815"
   Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      mRENT_ORG_ID = Frm.gOrg_ID
      mskOrgCode.Text = Frm.gOrg_Code & "-" & Frm.gORG_SUBCODE
      txtFromDesc.Text = Frm.gOrg_Name
   End If
   Unload Frm

   mLock.UnlockUI
   If mskOrgCode.enabled Then mskOrgCode.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Id_Operate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdLock_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If txtPercent.Locked Then
      txtPercent.Locked = False
      cmdLock.Caption = "แสดงข้อมูล"
      cmd608.enabled = False
      mCArray.Clear
      mCGridEx.Rebind
   Else
      If LoadData Then
         txtPercent.Locked = True
         cmdLock.Caption = "เปลี่ยนเงื่อนไข"
      Else
         GoTo BEFORE_EXIT:
      End If
   End If
   mskOrgCode.enabled = Not txtPercent.Locked
   cmdFrom.enabled = Not txtPercent.Locked
   txtFromDesc.Locked = txtPercent.Locked
   Frame2.enabled = Not txtPercent.Locked
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdLock_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

    Unload Me
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Set pCArray = New CgrdArray
   Call pCArray.init(CONST_REPAIR_COL_COUNT)
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Me.tag = mScreenNo
   cmdLock.tag = "SEARCH"
   cmd608.tag = "NEW-REPAIR-REQUEST"
   cmd432.tag = "EMSS432-" & gCurrBudgetEquipType
   
   Me.Caption = FORM_TITLE '& space(1) & "[" & SCREEN_ID & "]"
   Call InitForm_Style(Me)
   Call InitGrid
   
   cmd608.enabled = False
   opt1.value = True
   mskOrgCode.Mask = gConstOrgAddressMask
   mskOrgCode.Text = gConstOrgAddressFormat
   mskOrgCode.Text = gUser.Org_Code & "-" & gUser.Org_SubCode
   txtFromDesc.Text = gUser.ORG_NAME
   Call SetHighLightMaskEdBox(mskOrgCode)
   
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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditNone, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสระบบ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อระบบ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์ที่ครบกำหนด", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิเตอร์สะสม", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ต้นสังกัด", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignRight, , , False)

   m_TotalWidth = 18

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS431 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   txtFromDesc.Text = ""

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle

 Call SetHighLightMaskEdBox(mskOrgCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub opt1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   lblUnit.Caption = "ช.ม."

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "opt1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub opt2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   lblUnit.Caption = "วัน"

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "opt2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub opt3_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   lblUnit.Caption = "กม."

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "opt3_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtFrom_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MainMode = Ready Then
      MainMode = Initial
      txtFromDesc.Text = ""
   End If
   
   mLock.UnlockUI

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   LoadData = False
   
   If Not ValidateData Then
      mCArray.Clear
      mCGridEx.Rebind
      GoTo BEFORE_EXIT:
   End If

   If Not DisplayData Then
      mCArray.Clear
      Me.enabled = True
      mCGridEx.Rebind
      mskOrgCode.SetFocus
      GoTo BEFORE_EXIT:
   End If
   cmd608.enabled = False
   LoadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim temp_code As String
Dim temp_sub As String

   ValidateData = False
   
   If Trim$(mskOrgCode.Text) = gConstOrgAddressFormat Then
      MsgBox GetMsg(Missing_Data, "หน่วยงานผู้เช่า"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If mskOrgCode.enabled Then
         mskOrgCode.SetFocus
      End If
      GoTo BEFORE_EXIT:
   End If
   
   If mRENT_ORG_ID = "" Then
      temp_code = Left$(mskOrgCode.Text, 3)
      temp_sub = Right$(mskOrgCode.Text, 2)
      If Len(Trim$(Replace$(temp_sub, "_", ""))) = 0 Then
         temp_sub = "00"
      End If
      If Not GetOrgID(temp_code, temp_sub) Then
         GoTo BEFORE_EXIT
      End If
      mskOrgCode.Text = temp_code & "-" & temp_sub
   End If
   
   If Len(Trim$(txtPercent.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ระยะที่ใกล้ครบกำหนดการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtPercent.enabled Then
         txtPercent.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtPercent.Text) Then
      MsgBox GetMsg(Invalid_Data, "ระยะที่ใกล้ครบกำหนดการซ่อม"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtPercent.enabled Then
         txtPercent.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function DisplayData() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim selFormatMask As String
   Dim strOrgFullCode As String
   
   DisplayData = False
   
   strServiceName = "E4_SrhRepairSchedule"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgFullCode = Format_Org(mskOrgCode.Text, False)

   If Not SASDAddVar(gSASc, lngSin, "ORG_FULLCODE_FROM", strOrgFullCode) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_FULLCODE_TO", strOrgFullCode) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "S") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If opt1.value = True Then
      If Not SASDAddVar(gSASc, lngSin, "SP_ID", CONST_SP_ID_VOL1) Then
         GoTo BEFORE_EXIT
      End If
   ElseIf opt2.value = True Then
      If Not SASDAddVar(gSASc, lngSin, "SP_ID", CONST_SP_ID_VOL2) Then
         GoTo BEFORE_EXIT
      End If
   ElseIf opt3.value = True Then
      If Not SASDAddVar(gSASc, lngSin, "SP_ID", CONST_SP_ID_VOL3) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SRH_SCROPE", Trim$(txtPercent.Text)) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If

   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   If lngRecordCount <= 0 Then
      GoTo BEFORE_EXIT:
   End If

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 1 To lngRecordCount

      lngRow = i - 1
      
      pData(CONST_SELECT) = 0
      pData(CONST_NUMBER) = i
      
      If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then 'ในเงินทุน
         selFormatMask = gConstMachineMask9
      Else ' นอกเงินทุน
         selFormatMask = gConstMachineMask8
      End If
      pData(CONST_DOH_NO) = FormatMask(SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow), selFormatMask)
      
      pData(CONST_EQ_SYSTEM_CODE) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_CODE", lngRow)
      pData(CONST_EQ_SYSTEM_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_NAME", lngRow)
      pData(CONST_NEXT_METER) = SASDGetValue_Array(gSASc, lngSout, "NEXT_METER", lngRow)
      pData(CONST_METER_LAST_T) = SASDGetValue_Array(gSASc, lngSout, "METER_LAST_T", lngRow)
      pData(CONST_ORG_ID_RENT) = SASDGetValue_Array(gSASc, lngSout, "ORG_ID_RENT", lngRow)
      pData(CONST_ORG_ID_OWNER) = SASDGetValue_Array(gSASc, lngSout, "ORG_ID_OWNER", lngRow)
      pData(CONST_DOH_ID) = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", lngRow)
      pData(CONST_EQUIP_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQUIP_NAME", lngRow)
      pData(CONST_EQ_SYSTEM_ID) = SASDGetValue_Array(gSASc, lngSout, "EQ_SYSTEM_ID", lngRow)
      pData(CONST_METER_LAST_D) = SASDGetValue_Array(gSASc, lngSout, "METER_LAST_D", lngRow)
      pData(CONST_ORG_CODE_SCODE_RENT) = SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_RENT", lngRow)
      pData(CONST_ORG_CODE_SCODE_OWNER) = SASDGetValue_Array(gSASc, lngSout, "ORG_CODE_SCODE_OWNER", lngRow)
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If

   Next i

   mCGridEx.Rebind

   DisplayData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DisplayData")
   err.Raise gErrhandler.LastErrNo, "DisplayData", gErrhandler.LastErrMsg
End Function

Private Function GetOrgID(code As String, codeSub As String) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim strServiceName As String

   GetOrgID = False
   
   strServiceName = "E1_GetOrg"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "ORG_INT_TYPE", gOrgIntType.Internal) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_CODE", code) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_SUBCODE", codeSub) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "STATUS", "Y") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , True, "หน่วยงานผู้เช่า") Then
      GoTo BEFORE_EXIT
   End If

   mRENT_ORG_ID = gSASc.SASDGetValue(lngSout, "ORG_ID")
   txtFromDesc.Text = gSASc.SASDGetValue(lngSout, "ORG_NAME")
   
   GetOrgID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrgID")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim temp_code As String
Dim temp_sub As String

   If KeyCode = vbKeyReturn Then
      If Trim$(mskOrgCode.Text) = gConstOrgAddressFormat Then
         MsgBox GetMsg(Missing_Data, "ศูนย์เครื่องจักรกลผู้เช่าเครื่องจักรกล"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If mskOrgCode.enabled Then
            mskOrgCode.SetFocus
         End If
         GoTo BEFORE_EXIT:
      End If
      temp_code = Left$(mskOrgCode.Text, 3)
      temp_sub = Right$(mskOrgCode.Text, 2)
      If Len(Trim$(Replace$(temp_sub, "_", ""))) = 0 Then
         temp_sub = "00"
      End If
      If Not GetOrgID(temp_code, temp_sub) Then
         GoTo BEFORE_EXIT
      End If
      mskOrgCode.Text = temp_code & "-" & temp_sub
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle

   Dim lngValue As Long
   Dim blnHaveSelect As Boolean
   Dim i As Long

   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   If mCheckClick Then
      lngValue = val(mCArray.Data(grdData.RowIndex(grdData.row), CONST_SELECT))
      lngValue = (lngValue + 1) Mod 2
      mCArray.Data(grdData.RowIndex(grdData.row), CONST_SELECT) = lngValue
      Call mCGridEx.RefreshRowIndex(grdData.RowIndex(grdData.row))

'--- For Disabled cmdAdd When No Have Check(Grid) ---
      If lngValue = 0 Then
         For i = 1 To mCArray.ItemCount
            If val(mCArray.Data(grdData.RowIndex(i), CONST_SELECT)) = 1 Then
               blnHaveSelect = True
               Exit For
            End If
         Next i
         If Not blnHaveSelect Then
            cmd608.enabled = False
         End If
      Else
         cmd608.enabled = cBoolTag(cmd608.tag)
      End If
'-------------------------------------------------------
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle

   mCheckClick = False
   
   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   If grdData.HitTest(X, Y) <> jgexHTCell Then
      GoTo BEFORE_EXIT
   End If

   If grdData.ColFromPoint(X, Y).Index <> CONST_SELECT + 1 Then
      GoTo BEFORE_EXIT
   End If

   mCheckClick = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_MouseDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function CheckPermissionDoh_No() As Boolean
On Error GoTo ErrHandle
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim i As Long
   
   CheckPermissionDoh_No = False
   
   strServiceName = "E4_GetRepairReqEquip"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   '************* เลข 1 : ค้นหาเครื่องจักรกลเพื่อซ่อม ******************
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", 1) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   For i = 1 To mCArray.ItemCount
      If mCArray.Data(grdData.RowIndex(i), CONST_SELECT) = 1 Then
         If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Replace$(mCArray.Data(i, CONST_DOH_NO), "-", "")) Then
            GoTo BEFORE_EXIT
         End If
         pDoh_no = mCArray.Data(i, CONST_DOH_NO)
         Exit For
      End If
   Next i
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   CheckPermissionDoh_No = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "CheckPermissionDoh_No")
   err.Raise gErrhandler.LastErrNo, "CheckPermissionDoh_No", gErrhandler.LastErrMsg
End Function

Private Function CheckDoh_id() As Boolean
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim blnHaveSelect As Boolean

   CheckDoh_id = False
   
   For i = 1 To mCArray.ItemCount
      If mCArray.Data(grdData.RowIndex(i), CONST_SELECT) = 1 Then
         blnHaveSelect = True
         For j = 1 To mCArray.ItemCount
            If mCArray.Data(j, CONST_SELECT) = 1 Then
               If i <> j Then
                  If mCArray.Data(i, CONST_DOH_ID) <> mCArray.Data(j, CONST_DOH_ID) Then
                     blnHaveSelect = False
                     Exit For
                  End If
               End If
            End If
         Next j
         
         If Not blnHaveSelect Then
            MsgBox GetMsg(Invalid_Data, "หมายเลขเครื่องจักรกล"), vbExclamation, MSG_TITLE_EXCLAMATION
            Me.enabled = True
            If grdData.enabled Then
               grdData.row = i
               grdData.SetFocus
            End If
            GoTo BEFORE_EXIT:
         End If
      End If
   Next i
   
   CheckDoh_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDoh_id")
   err.Raise gErrhandler.LastErrNo, "CheckDoh_id", gErrhandler.LastErrMsg
End Function

Private Sub CreateData()
On Error GoTo ErrHandle
Dim i As Long
Dim j As Long
Dim COUNT As Long
Dim pData() As String

   COUNT = 1
   For i = 1 To mCArray.ItemCount
      If mCArray.Data(grdData.RowIndex(i), CONST_SELECT) = 1 Then
         ReDim pData(CONST_REPAIR_COL_COUNT - 1) As String
         pData(CONST_REPAIR_NUMBER) = COUNT
         pData(CONST_REPAIR_DESC) = mCArray.Data(grdData.RowIndex(i), CONST_EQ_SYSTEM_NAME)
         pData(CONST_REPAIR_EQ_SYSTEM_ID) = mCArray.Data(grdData.RowIndex(i), CONST_EQ_SYSTEM_ID)
         pData(CONST_REPAIR_EQ_SYSTEM_CODE) = mCArray.Data(grdData.RowIndex(i), CONST_EQ_SYSTEM_CODE)
         pData(CONST_REPAIR_EQ_SYSTEM_NAME) = mCArray.Data(grdData.RowIndex(i), CONST_EQ_SYSTEM_NAME)
         pData(CONST_REPAIR_ESTIMATE_EXPENSE) = ""
         pCArray.Add pData
         COUNT = COUNT + 1
      End If
   Next i

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CreateData")
   err.Raise gErrhandler.LastErrNo, "CreateData", gErrhandler.LastErrMsg
End Sub

Private Sub txtPercent_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtPercent)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPercent_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetCmd()
On Error GoTo ErrHandle
   
   cmdLock.enabled = cBoolTag(cmdLock.tag)
   cmd608.enabled = cBoolTag(cmd608.tag)
   cmd432.enabled = cBoolTag(cmd432.tag)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCmd")
   err.Raise gErrhandler.LastErrNo, "SetCmd", gErrhandler.LastErrMsg
End Sub
