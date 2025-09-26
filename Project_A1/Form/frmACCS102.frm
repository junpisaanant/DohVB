VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS102 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7290
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12180
   LinkTopic       =   "Form1"
   ScaleHeight     =   7290
   ScaleWidth      =   12180
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExport 
      Caption         =   "นำลง File"
      Height          =   375
      Left            =   1440
      TabIndex        =   22
      Top             =   6740
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   13
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDetail 
      Caption         =   "กันเงิน"
      Height          =   375
      Left            =   0
      TabIndex        =   12
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   0
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1665
         Left            =   90
         TabIndex        =   14
         Top             =   120
         Width           =   11535
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Left            =   1710
            TabIndex        =   4
            Top             =   720
            Width           =   1605
            _ExtentX        =   2831
            _ExtentY        =   556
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
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   300
            Left            =   9930
            TabIndex        =   11
            Top             =   720
            Width           =   1335
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   300
            Left            =   9930
            TabIndex        =   10
            Top             =   315
            Width           =   1335
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2490
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   330
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen_To 
            Height          =   315
            Left            =   5550
            Style           =   1  'Graphical
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   1110
            Width           =   375
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   2880
            Style           =   1  'Graphical
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   1110
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskOrg 
            Height          =   315
            Left            =   1710
            TabIndex        =   1
            Top             =   330
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2910
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   330
            Width           =   4260
            _ExtentX        =   7514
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Left            =   1710
            TabIndex        =   6
            Top             =   1110
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate_To 
            Height          =   315
            Left            =   4380
            TabIndex        =   8
            Top             =   1110
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtReqNo 
            Height          =   315
            Left            =   4380
            TabIndex        =   5
            Top             =   720
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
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
         Begin VB.Label lblReqNo 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ใบเบิก"
            Height          =   225
            Left            =   3330
            TabIndex        =   21
            Top             =   780
            Width           =   945
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   915
            TabIndex        =   18
            Top             =   360
            Width           =   720
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่ พ.1-01 "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   660
            TabIndex        =   17
            Top             =   765
            Width           =   975
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึงวันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   3420
            TabIndex        =   16
            Top             =   1155
            Width           =   870
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-01 "
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   135
            TabIndex        =   15
            Top             =   1155
            Width           =   1500
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4875
         Left            =   90
         TabIndex        =   19
         Top             =   1830
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   8599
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
         FormatStyle(1)  =   "frmACCS102.frx":0000
         FormatStyle(2)  =   "frmACCS102.frx":015C
         FormatStyle(3)  =   "frmACCS102.frx":020C
         FormatStyle(4)  =   "frmACCS102.frx":02C0
         FormatStyle(5)  =   "frmACCS102.frx":0398
         FormatStyle(6)  =   "frmACCS102.frx":0450
         FormatStyle(7)  =   "frmACCS102.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS102.frx":0550
      End
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Caption         =   "เลขที่ พ.1-01 "
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   0
      TabIndex        =   20
      Top             =   0
      Width           =   975
   End
End
Attribute VB_Name = "frmACCS102"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS102"
Private Const SCREEN_ID = "ACCS102"
Private Const TITLE_NAME = "สืบค้น พ.1-01 เพื่อกันเงิน"
Private CountAct As Long
Private Const CONST_TEXT_REQ_TYPE_R = "ขอซื้อเพื่อซ่อมเอง"
Private Const CONST_TEXT_REQ_TYPE_S = "ขอซื้อเพื่อ Stock"
Private Const CONST_TEXT_REQ_TYPE_P = "ขอจ้าง"

Private Const CONST_TEXT_REQ_TYPE_R_E10 = "ขอจัดซื้อแบบซื้อมาจ่ายไป"
Private Const CONST_TEXT_REQ_TYPE_S_E10 = "ขอจัดซื้อเพื่อเข้าคลังพัสดุ"

Private Const CONST_TEXT_REQ_TYPE_E_E11 = "ขอจัดซื้อเครื่องจักรกล"
Private Const CONST_TEXT_REQ_TYPE_P_E11 = "ขอจัดซื้อครุภัณฑ์สำนักงาน"
Private Const CONST_TEXT_REQ_TYPE_S_E11 = "ขอจ้าง"

Private Const CONST_REQ_TYPE_R = "R"
Private Const CONST_REQ_TYPE_S = "S"
Private Const CONST_REQ_TYPE_E = "E"
Private Const CONST_REQ_TYPE_P = "P"

Private Const CONST_F101_TYPE_E6 = "A"
Private Const CONST_F101_TYPE_E10 = "B"
Private Const CONST_F101_TYPE_A1 = "C"
Private Const CONST_F101_TYPE_E11 = "E"

Private m_Org_Code As String
Private WithEvents frmReserveMoney As frmACCS104
Attribute frmReserveMoney.VB_VarHelpID = -1

Private Enum COL
   C_F101_NO = 0
   C_F101_DATE
   C_REQ_TYPE
   C_PROCURE_METHOD
   C_TOTAL_AMT
   C_F101_TYPE
   C_REQ_NO
   C_F101_ID
   C_COUNT
End Enum

Private iMode As Enum_ScrMode

Private mClsOrg As clsOrg
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private engine As String
Private blnEOF As Boolean
Private mErrCode As Long
Private mCondition As String

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdData.Enabled = False
         cmdDetail.Enabled = False
         cmdExport.Enabled = False

      Case Ready
         grdData.Enabled = True
         cmdDetail.Enabled = True
         cmdExport.Enabled = True

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub CmdCalen_To_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ClickCalendar(mskDate_To)
If Not mLock Is Nothing Then mLock.UnlockUI
If mskDate_To.Enabled Then mskDate_To.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not CheckScreenPermission(gA1_FORM_MENU_TAB0_CODE, gA1_FORM_RESERVE_MONEY_CODE) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckScreenPermission(gA1_FORM_RESERVE_MONEY_CODE, SERVICE_CODE_ADD, "เพิ่ม") Then
      GoTo BEFORE_EXIT
   End If

   Set frmReserveMoney = New frmACCS104
    
   frmReserveMoney.P_FLAG = True
   
   Load frmReserveMoney
   
   frmReserveMoney.P_ORG_ID = mClsOrg.ORG_ID
   frmReserveMoney.P_ORG_CODE = mClsOrg.ORG_FULLCODE
   frmReserveMoney.P_ORG_NAME = mClsOrg.Org_Name
   frmReserveMoney.P_F101_NO = mCArray(grdData.row, COL.C_F101_NO)
   frmReserveMoney.P_F101_DATE = mCArray(grdData.row, COL.C_F101_DATE)
   frmReserveMoney.P_TOTAL_AMT = mCArray(grdData.row, COL.C_TOTAL_AMT)
   frmReserveMoney.P_F101_ID = mCArray(grdData.row, COL.C_F101_ID)
   frmReserveMoney.P_REQ_NO = mCArray(grdData.row, COL.C_REQ_NO)
   frmReserveMoney.P_F101_TYPE = mCArray(grdData.row, COL.C_F101_TYPE)
   frmReserveMoney.lblF101.Caption = "เลขที่ พ.1-01"
   frmReserveMoney.lblDateF101.Caption = "วันที่ พ.1-01"
   frmReserveMoney.lblReqNo.Visible = True
   frmReserveMoney.txtReqNo.Visible = True
   
   If (mCArray(grdData.row, COL.C_F101_TYPE) = gDOC_REQ_TYPE_E6 Or _
       mCArray(grdData.row, COL.C_F101_TYPE) = gDOC_REQ_TYPE_E10 Or _
       mCArray(grdData.row, COL.C_F101_TYPE) = gDOC_REQ_TYPE_E11) Then
      frmReserveMoney.cmdDetail.Visible = True
      frmReserveMoney.cmdDetail.Enabled = True
   Else
      frmReserveMoney.cmdDetail.Visible = False
      frmReserveMoney.cmdDetail.Enabled = False
   End If
   
   If Not frmReserveMoney.GetF101 Then
      Set frmReserveMoney = Nothing
      GoTo BEFORE_EXIT
   End If
   
   Call Openform_Child(frmReserveMoney, frmMain.hWnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetail_Click")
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

Private Sub cmdExport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mSmtis As clsSmtis
   Dim frm As frmACCS102_1
   Dim fName As String
   Dim fPath As String
   Set frm = New frmACCS102_1

   frm.ENABLE_CHKBOX = False
   frm.fromSCREEN = SCREEN_ID
   Load frm
   frm.Show vbModal

   If Not frm.isConFirm Then GoTo BEFORE_EXIT
   If Not frm.isChkBox Then GoTo BEFORE_EXIT

   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orPortrait
   cls.set_CONDITION = mCondition
   cls.ColumnFormat = "5|3|5|5|3"

   If Not ValidateFileName(Trim$(frm.FileName)) Then Unload frmPreview: GoTo BEFORE_EXIT
   frmPreview.mSVSP.SaveFile = True
   frmPreview.mSVSP.FileName = Trim$(frm.FileName)
   Call frmPreview.mSVSP.OpenSaveFile

   If cls.Previews(mErrCode) Then
      MsgBox "นำลงไฟล์ข้อมูลเรียบร้อยแล้ว", vbOKOnly, MSG_TITLE_INFORMATION
   Else
      GoTo BEFORE_EXIT
   End If
'   Call Openform_Child(frmPreview, frmMain.hWnd, True)

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   m_Org_Code = mClsOrg.ORG_FULLCODE
   Call OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg)
   If m_Org_Code <> mClsOrg.ORG_FULLCODE Then Call ClearGrid
   mLock.UnlockUI

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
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
   
   iMode = Initial
   Call SetLocalMode(iMode)
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT

   iMode = Ready
   Call SetLocalMode(iMode)

   Call SetPrintCondition

   If gUser.ORG_CENTER = "Y" And mClsOrg.ORG_CENTER = "N" Then
      cmdDetail.Enabled = False
   End If

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mClsOrg = New clsOrg
   mskOrg.text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.text = gUser.Org_Name
   mClsOrg.ORG_ID = gUser.ORG_ID

   Me.tag = SCREEN_ID
   
   cmdDetail.tag = "DETAIL"
   cmdSearch.tag = "SEARCH"

   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen.Visible = True
   cmdCalen_To.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen_To.Visible = True
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   If gUser.ORG_CENTER = "N" Then
      cmdFind.Enabled = False
      mskOrg.Enabled = False
   End If
   
   iMode = Initial
   Call SetLocalMode(iMode)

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

Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate.Enabled Then mskDate.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
m_TotalWidth = 17
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-01", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-01", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขอซื้อ / ขอจ้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วิธีการ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 3, jgexAlignRight)


   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)


   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional ShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

   LoadData = False
   mCArray.Clear
   mCGridEX.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_NO", Trim$(txtDocNo.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQUEST_NO", Trim$(txtReqNo.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DATE", DateDMY2YMD(Trim$(mskDate.text))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DATE", DateDMY2YMD(Trim$(mskDate_To.text))) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A1_LstForReserveMoney", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , ShowMsg) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "RESERVE_RCNT"))
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, RowPipe, Rowcount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   ReDim pData(COL.C_COUNT) As String
  
   For i = 0 To Rowcount - 1
      Call cls.SetValue(i, "RESERVE_REC")
      
      pData(COL.C_F101_ID) = cls.GetValue(i)
      pData(COL.C_F101_TYPE) = cls.GetValue(i)
      pData(COL.C_F101_NO) = cls.GetValue(i)
      pData(COL.C_F101_DATE) = ThaiDate(cls.GetValue(i))
      pData(COL.C_REQ_TYPE) = cls.GetValue(i)
      If pData(COL.C_REQ_TYPE) = CONST_REQ_TYPE_R Then
         If pData(COL.C_F101_TYPE) = CONST_F101_TYPE_E6 Then
            pData(COL.C_REQ_TYPE) = CONST_TEXT_REQ_TYPE_R
         ElseIf pData(COL.C_F101_TYPE) = CONST_F101_TYPE_E10 Then
            pData(COL.C_REQ_TYPE) = CONST_TEXT_REQ_TYPE_R_E10
         End If
      ElseIf pData(COL.C_REQ_TYPE) = CONST_REQ_TYPE_S Then
         If pData(COL.C_F101_TYPE) = CONST_F101_TYPE_E6 Then
            pData(COL.C_REQ_TYPE) = CONST_TEXT_REQ_TYPE_S
         ElseIf pData(COL.C_F101_TYPE) = CONST_F101_TYPE_E10 Then
            pData(COL.C_REQ_TYPE) = CONST_TEXT_REQ_TYPE_S_E10
         ElseIf pData(COL.C_F101_TYPE) = CONST_F101_TYPE_E11 Then
            pData(COL.C_REQ_TYPE) = CONST_TEXT_REQ_TYPE_S_E11
         End If
      ElseIf pData(COL.C_REQ_TYPE) = CONST_REQ_TYPE_P Then
         If pData(COL.C_F101_TYPE) = CONST_F101_TYPE_A1 Or pData(COL.C_F101_TYPE) = CONST_F101_TYPE_E6 Then
            pData(COL.C_REQ_TYPE) = CONST_TEXT_REQ_TYPE_P
         ElseIf pData(COL.C_F101_TYPE) = CONST_F101_TYPE_E11 Then
            pData(COL.C_REQ_TYPE) = CONST_TEXT_REQ_TYPE_P_E11
         End If
      ElseIf pData(COL.C_REQ_TYPE) = CONST_REQ_TYPE_E Then
         If pData(COL.C_F101_TYPE) = CONST_F101_TYPE_E11 Then
            pData(COL.C_REQ_TYPE) = CONST_TEXT_REQ_TYPE_E_E11
         End If
      End If
      pData(COL.C_PROCURE_METHOD) = cls.GetValue(i)
      pData(COL.C_TOTAL_AMT) = Format_Money(cls.GetValue(i))
      pData(COL.C_REQ_NO) = StrReverse(Replace(StrReverse(Replace(SASDGetValue_Array(gSaSc, rcode, "REQUEST_NO", i), "|", ", ")), ",", "", 1, 1))
      mCArray.Add pData
   Next i
   
   mCGridEX.Rebind

   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS102 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmReserveMoney_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not LoadData(False) Then
      iMode = Initial
   Else
      iMode = Ready
   End If
   
   Call SetLocalMode(iMode)
   
   mCGridEX.Rebind
   
   Set frmReserveMoney = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmReserveMoney_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   iMode = Initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   Err.Raise gErrhandler.LastErrNo, "mskDate_Change", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_To_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   iMode = Initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_To_Change")
   Err.Raise gErrhandler.LastErrNo, "mskDate_To_Change", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgName.text = ""
   Call ClearGrid
   
   iMode = Initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg)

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

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not Trim$(mskOrg) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg) Then
         txtOrgName.text = mClsOrg.Org_Name
         mskOrg.text = mClsOrg.ORG_FULLCODE
      Else
         mClsOrg.ORG_ID = ""
         mskOrg.text = gConstOrgFormat
      End If
   End If

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim WhichErr As Enum_ErrorType

   ValidateData = False

   If Trim$(mskOrg.text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(mskOrg.text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg) Then
         txtOrgName.text = mClsOrg.Org_Name
         mskOrg.text = mClsOrg.ORG_FULLCODE
      Else
         GoTo BEFORE_EXIT
      End If
   End If
      
   If Not AccValidate_Date(mskDate.text, "วันที่(จาก) ", , True) Then
      mLock.UnlockUI
      If mskDate.Visible And mskDate.Enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate, mskDate_To, "วันที่(จาก) ", "วันที่ (ถึง) ", , , , WhichErr) Then
      Select Case WhichErr
         Case ERR_TYPE_FROM
            mLock.UnlockUI
            If mskDate.Visible And mskDate.Enabled Then
               mskDate.SetFocus
            End If
            GoTo BEFORE_EXIT
         
         Case ERR_TYPE_TO
            mLock.UnlockUI
            If mskDate_To.Visible And mskDate.Enabled Then
               mskDate_To.SetFocus
            End If
            GoTo BEFORE_EXIT
         End Select
   End If
   

ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle
        
   If gUser.ORG_CENTER = "Y" Then
      mskOrg.text = gConstOrgAddressFormat
      txtOrgName.text = ""
      Set mClsOrg = New clsOrg
   End If
   
   txtDocNo.text = ""
   txtReqNo.text = ""
         
   mskDate.text = gConstMskDate
   mskDate_To.text = gConstMskDate
         
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdDetail.Enabled = False
   cmdExport.Enabled = False
   mCondition = ""
   mLock.UnlockUI: If mskOrg.Enabled Then mskOrg.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   cmdDetail.Enabled = False
   cmdExport.Enabled = False
   mCondition = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub txtDocNo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   iMode = Initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   Err.Raise gErrhandler.LastErrNo, "txtDocNo_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtReqNo_Change()
On Error GoTo ErrHandle
   
   Call ClearGrid
   iMode = Initial
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReqNo_Change")
   Err.Raise gErrhandler.LastErrNo, "txtReqNo_Change", gErrhandler.LastErrMsg
End Sub

Private Sub SetPrintCondition()
On Error GoTo ErrHandle
   Dim separateChar As String
   Dim strTemp As String

   mCondition = ""
   separateChar = ""

   If Not mskOrg.text = gConstOrgAddressFormat Then
      mCondition = mCondition & separateChar & lblOrg.Caption & " " & mskOrg.text & " : " & txtOrgName.text
      separateChar = ", "
   End If

   If Not Trim$(txtDocNo.text) = "" Then
      mCondition = mCondition & separateChar & Label1.Caption & " : " & txtDocNo.text
      separateChar = ", "
   End If

   If Not Trim$(txtReqNo.text) = "" Then
      mCondition = mCondition & separateChar & lblReqNo.Caption & " : " & txtReqNo.text
      separateChar = ", "
   End If

   If Not mskDate.text = gConstMskDate Then
      mCondition = mCondition & separateChar & Label7.Caption & " : " & mskDate.text
      If Not mskDate_To.text = gConstMskDate Then
         separateChar = " "
         mCondition = mCondition & separateChar & Label4.Caption & " : " & mskDate_To.text
      End If
      separateChar = ", "
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPrintCondition")
   Err.Raise gErrhandler.LastErrNo, "SetPrintCondition", gErrhandler.LastErrMsg
End Sub
