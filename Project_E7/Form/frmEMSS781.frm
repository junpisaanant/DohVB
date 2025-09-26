VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS781 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9345
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14145
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9345
   ScaleWidth      =   14145
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6555
      Left            =   0
      TabIndex        =   13
      Top             =   0
      Width           =   11700
      Begin GridEX20.GridEX grdData 
         Height          =   4575
         Left            =   90
         TabIndex        =   11
         Top             =   1815
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   8070
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   8
         Column(1)       =   "frmEMSS781.frx":0000
         Column(2)       =   "frmEMSS781.frx":0168
         Column(3)       =   "frmEMSS781.frx":029C
         Column(4)       =   "frmEMSS781.frx":03CC
         Column(5)       =   "frmEMSS781.frx":04FC
         Column(6)       =   "frmEMSS781.frx":063C
         Column(7)       =   "frmEMSS781.frx":0764
         Column(8)       =   "frmEMSS781.frx":0890
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS781.frx":09B4
         FormatStyle(2)  =   "frmEMSS781.frx":0B10
         FormatStyle(3)  =   "frmEMSS781.frx":0BC0
         FormatStyle(4)  =   "frmEMSS781.frx":0C74
         FormatStyle(5)  =   "frmEMSS781.frx":0D4C
         FormatStyle(6)  =   "frmEMSS781.frx":0E04
         ImageCount      =   0
         PrinterProperties=   "frmEMSS781.frx":0EE4
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1545
         Left            =   90
         TabIndex        =   14
         Top             =   240
         Width           =   11535
         Begin VB.ComboBox cboPeriod 
            Height          =   315
            Left            =   4755
            Style           =   2  'Dropdown List
            TabIndex        =   1
            Top             =   270
            Width           =   735
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   0
            Left            =   2595
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   660
            Width           =   315
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   390
            Left            =   10290
            TabIndex        =   9
            Top             =   180
            Width           =   1170
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   390
            Left            =   10290
            TabIndex        =   10
            Top             =   630
            Width           =   1170
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   16
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   15
            Top             =   0
            Width           =   0
         End
         Begin VB.CommandButton cmdView 
            Caption         =   "..."
            Height          =   300
            Index           =   1
            Left            =   6690
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   675
            Width           =   315
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   1830
            Style           =   2  'Dropdown List
            TabIndex        =   8
            Top             =   1050
            Width           =   1785
         End
         Begin EMS.SmartTextBox txtOrgNameFrom 
            Height          =   315
            Left            =   2955
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   660
            Width           =   2505
            _ExtentX        =   4419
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
         Begin EMS.SmartTextBox txtOrgNameTo 
            Height          =   315
            Left            =   7050
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   675
            Width           =   2505
            _ExtentX        =   4419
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
         Begin MSMask.MaskEdBox mskOrgCodeFrom 
            Height          =   300
            Left            =   1830
            TabIndex        =   2
            Top             =   675
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCodeTo 
            Height          =   300
            Left            =   5925
            TabIndex        =   5
            Top             =   675
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1815
            TabIndex        =   0
            Top             =   270
            Width           =   720
            _ExtentX        =   1270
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
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "งวดที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4320
            TabIndex        =   20
            Top             =   330
            Width           =   375
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   825
            TabIndex        =   21
            Top             =   270
            Width           =   870
         End
         Begin VB.Label lblOrgCodeFrom 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   195
            TabIndex        =   19
            Top             =   660
            Width           =   1575
         End
         Begin VB.Label lblOrgCodeTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   5685
            TabIndex        =   18
            Top             =   675
            Width           =   180
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00000000&
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1305
            TabIndex        =   17
            Top             =   1110
            Width           =   465
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   435
      Left            =   10395
      TabIndex        =   12
      Top             =   6600
      Width           =   1170
   End
   Begin EMS.uEMSPrintSearch ctlPrintFile 
      Height          =   495
      Left            =   0
      TabIndex        =   22
      Top             =   6600
      Width           =   8115
      _ExtentX        =   14314
      _ExtentY        =   873
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11940
      Top             =   450
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS781"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mGridEX As CGridEX
Private mArray As CGrdArray
Private mClsReport As clsReport
Private mLock As clsLockUI

Private Const MODULE_NAME = "frmEMSS781"
Private Const TITLE_NAME = "สืบค้นศูนย์เครื่องจักรกลที่ยังไม่ทำสรุปพัสดุคงคลังประจำปี"
Private Const SCREEN_ID = "EMSS781"
Private Const FilterPic = "Text (*.txt)|*.txt"

Private Const CONST_COL_COUNT = 6
Private Const CONST_COUNT = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_NAME = 2
Private Const CONST_SUM_12_DATE = 3
Private Const CONST_SUM_24_DATE = 4
Private Const CONST_AUDIT_DATE = 5

Private Const CONST_ALL = "ทั้งหมด"
Private Const CONST_R_COMPLETE = "สรุปแล้ว"
Private Const CONST_R_UN_COMPLETE = "ยังไม่สรุป"
Private Const CONST_12 = "12"
Private Const CONST_24 = "24"

Private mOrgIDFrom As String
Private mOrgIDTo As String

Private mOrgCodeFrom As String
Private mOrgCodeTo As String
Private mYear As String
Private mPERIOD As String
Private mStatus As String

Private mErrCode As Long

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClearField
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS781 = Nothing

   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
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
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
      
   ctlPrintFile.Enabled = True
   mLock.UnlockUI
   grdData.SetFocus
   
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

'- Edit to Error Protection when press cancel button

Private Sub cmdView_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sData As String
   Dim frm As Form
   
   Screen.MousePointer = vbHourglass
   Select Case index
      Case 0
         Set frm = New frmEMSS728
         frm.gService_Name = "สำนักและหน่วยงาน ภายในกรมทางหลวงทั้งหมด"
         'Frm.gAmphur_Level = "N"
         Load frm
         frm.show vbModal
      
         If Not frm.SelectCancel Then
            mOrgIDFrom = CLng(frm.gORG_ID)
            mskOrgCodeFrom.Text = IIf((frm.gORG_CODE + "-" + frm.gORG_SUBCODE) = "-", _
                                        mskOrgCodeFrom.Text, _
                                        (frm.gORG_CODE + "-" + frm.gORG_SUBCODE)) 'ป้องกันการ Error จากการกด Cancel
            txtOrgNameFrom.Text = IIf(frm.gOrg_Name <> "", frm.gOrg_Name, txtOrgNameFrom.Text)
         End If
         mLock.UnlockUI: If mskOrgCodeFrom.Enabled Then mskOrgCodeFrom.SetFocus
         Unload frm
      Case 1
         Set frm = New frmEMSS728
         frm.gService_Name = "สำนักและหน่วยงาน ภายในกรมทางหลวงทั้งหมด"
         'Frm.gAmphur_Level = "N"
         Load frm
         frm.show vbModal
      
         If Not frm.SelectCancel Then
            mOrgIDTo = CLng(frm.gORG_ID)
            mskOrgCodeFrom.Text = IIf((frm.gORG_CODE + "-" + frm.gORG_SUBCODE) = "-", _
                                        mskOrgCodeFrom.Text, _
                                        (frm.gORG_CODE + "-" + frm.gORG_SUBCODE)) 'ป้องกันการ Error จากการกด Cancel
            txtOrgNameFrom.Text = IIf(frm.gOrg_Name <> "", frm.gOrg_Name, txtOrgNameFrom.Text)
         End If
         mLock.UnlockUI: If mskOrgCodeTo.Enabled Then mskOrgCodeTo.SetFocus
         Unload frm
   End Select
   Screen.MousePointer = vbDefault
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ctlPrintFile_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim pCondition As String
   Dim separateChar As String
   
   separateChar = ""
   If GetLenght(mYear) > 0 Then
      pCondition = pCondition & separateChar & "ปีงบประมาณ " & mYear
      separateChar = ", "
   End If
   
   If GetLenght(mPERIOD) > 0 Then
      pCondition = pCondition & separateChar & "งวดที่ " & mPERIOD
      separateChar = ", "
   End If
   
   If GetLenght(mOrgCodeFrom) > 0 Then
      pCondition = pCondition & separateChar & "ศูนย์เครื่องจักรกล " & mOrgCodeFrom
      If GetLenght(mOrgCodeTo) > 0 And Not (mOrgCodeFrom = mOrgCodeTo) Then
         pCondition = pCondition & " ถึง " & mOrgCodeTo
      End If
      separateChar = ", "
   End If
   
   If GetLenght(cboStatus) > 0 Then
      pCondition = pCondition & separateChar & "สถานะ " & cboStatus
      separateChar = ", "
   End If
   
   ctlPrintFile.ReportCondition = pCondition
   ctlPrintFile.UseDefault = True
   ctlPrintFile.GridData = grdData
   ctlPrintFile.DGrd = mGridEX
   ctlPrintFile.GridArr = mArray
   ctlPrintFile.ReportName = TITLE_NAME
   ctlPrintFile.SCREEN_NO = SCREEN_ID
   ctlPrintFile.PrintColumn = CONST_COL_COUNT
   ctlPrintFile.HeaderFormat = "^1|^5|^5|^3|^3|^3;"
   ctlPrintFile.DataFormat = "^1|^5|<5|^3|^3|^3;"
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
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

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is OptionButton Then
         obj.value = False
      End If
   Next

   mskOrgCodeFrom.Text = gConstOrgFormat
   mskOrgCodeFrom.tag = ""
   mskOrgCodeTo.Text = gConstOrgFormat
   mskOrgCodeTo.tag = ""
   cboPeriod.listindex = -1
   cboStatus.listindex = 0
   mOrgIDFrom = ""
   mOrgIDTo = ""
   Call ClearGrid
   mLock.UnlockUI
   Call CtrlSetFocus(txtYear)
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mArray.Clear
   mGridEX.Rebind
   ctlPrintFile.ClearField
   ctlPrintFile.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สรุปประจำงวด ที่ 12", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สรุปประจำงวด ที่ 24", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ตรวจสอบคงคลังประจำปี", 3, jgexAlignCenter)
   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mArray.Init(CONST_COL_COUNT)
   Call mGridEX.InitObject(grdData, mArray, , True)
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   grdData.AllowEdit = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.Init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call mLock.Init(Me)
   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CGrdArray
   Call InitGrid
'   cmdPrint.enabled = False
'   cmdToFile.enabled = False
'   txtToFile.Locked = True
'   chkToFile.value = False
'   Frame3.enabled = False
   
   cboStatus.AddItem CONST_ALL
   cboStatus.AddItem CONST_R_COMPLETE
   cboStatus.AddItem CONST_R_UN_COMPLETE
   cboStatus.listindex = 0

   cboPeriod.AddItem CONST_12
   cboPeriod.AddItem CONST_24
   
   txtYear.Text = gUser.Default_Budget_Year
   mskOrgCodeFrom.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgNameFrom.Text = gUser.Org_Name
   mOrgIDFrom = gUser.Org_ID
   
   ctlPrintFile.Enabled = False
   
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

Private Sub cboPeriod_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboPeriod_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeFrom_Change()
On Error GoTo ErrHandle

   txtOrgNameFrom.Text = ""
   mskOrgCodeFrom.tag = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeFrom_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCodeFrom)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeFrom_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeFrom_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sOrgID As String
   Dim sOrgName As String

   If mskOrgCodeFrom.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      mLock.UnlockUI
      If Not Validate_Org(mskOrgCodeFrom, , lblOrgCodeFrom.Caption) Then mLock.UnlockUI: If mskOrgCodeFrom.Enabled Then mskOrgCodeFrom.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCodeFrom, lblOrgCodeFrom.Caption, sOrgName, sOrgID) Then mLock.UnlockUI: If mskOrgCodeFrom.Enabled Then mskOrgCodeFrom.SetFocus: GoTo BEFORE_EXIT
      txtOrgNameFrom.Text = sOrgName
      mOrgIDFrom = sOrgID
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeFrom_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeTo_Change()
On Error GoTo ErrHandle
   
   txtOrgNameTo.Text = ""
   mskOrgCodeTo.tag = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeTo_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCodeTo)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCodeTo_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sOrgID As String
   Dim sOrgName As String

   'If mskOrgCodeFrom.Text = gConstOrgFormat Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      mLock.UnlockUI
      If Not Validate_Org(mskOrgCodeTo, , lblOrgCodeTo.Caption) Then mLock.UnlockUI: If mskOrgCodeTo.Enabled Then mskOrgCodeTo.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCodeTo, lblOrgCodeTo.Caption, sOrgName, sOrgID) Then mLock.UnlockUI: If mskOrgCodeTo.Enabled Then mskOrgCodeTo.SetFocus: GoTo BEFORE_EXIT
      txtOrgNameTo.Text = sOrgName
      mOrgIDTo = sOrgID
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCodeTo_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Click()
On Error GoTo ErrHandle
   
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim enErrorType As Enum_ErrorType
   
   ValidateData = False

   If Not EmsValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      Call CtrlSetFocus(txtYear)
      GoTo BEFORE_EXIT
   End If
   
   If Not EmsValidate_Org_FromTo_Ex(mskOrgCodeFrom, txtOrgNameFrom, mskOrgCodeTo, txtOrgNameTo, "ศูนย์เครื่องจักรกล จาก", "ศูนย์เครื่องจักรกล ถึง", False, False, enErrorType) Then
      mLock.UnlockUI
      Call CtrlSetFocusFromTo(mskOrgCodeFrom, mskOrgCodeTo, enErrorType)
      GoTo BEFORE_EXIT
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
   Dim pRef As Long
   Dim nRows As Long
   Dim nCols As Long
   Dim lRows As Long
   Dim lcols As Long
   Dim sData As String
   Dim pData() As String
   Dim blnFlagOverLimitRows As Boolean
   Dim bEOF As Boolean

   LoadData = False
   mArray.Clear
   mGridEX.Rebind
   
   pSASD = gSASc.SASDAlloc
   If Not AddVariable(pSASD) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, "E7_SrhPartSummary", pSASD, pRef, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSASc, pRef) Then
      GoTo BEFORE_EXIT
   End If

   'Output Data
   nRows = CLng(SASDGetValue(gSASc, pRef, "ROW_COUNT"))
   nCols = CLng(SASDGetValue(gSASc, pRef, "COL_COUNT"))
   
   ReDim pData(CONST_COL_COUNT - 1) As String

   For lRows = 0 To nRows - 1
      lcols = 1
      sData = SASDGetValue_Array(gSASc, pRef, "RECORD", lRows)
      
      pData(CONST_COUNT) = lRows + 1
      pData(CONST_ORG_CODE) = Format_Org(GetParam(sData, lcols, bEOF))
      pData(CONST_ORG_NAME) = GetParam(sData, lcols, bEOF)
      pData(CONST_SUM_12_DATE) = UserDateToThai(GetParam(sData, lcols, bEOF), True)
      pData(CONST_SUM_24_DATE) = UserDateToThai(GetParam(sData, lcols, bEOF), True)
      pData(CONST_AUDIT_DATE) = UserDateToThai(GetParam(sData, lcols, bEOF), True)
      mArray.Add pData
   Next lRows

   mGridEX.Rebind
   
   LoadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function AddVariable(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim sTemp As String
   AddVariable = False
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
mOrgCodeFrom = ""
mOrgCodeTo = ""
mYear = ""
mPERIOD = ""
mStatus = ""

   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Not Validate_Year(txtYear, True) Then
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   Else
      mYear = txtYear.Text
      If Not SASDAddVar(gSASc, pSASD, "BUDGET_YEAR", txtYear.Text) Then GoTo BEFORE_EXIT
   End If

   If Trim$(mskOrgCodeFrom.Text) <> gConstOrgFormat Then
      mOrgCodeFrom = mskOrgCodeFrom.Text
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_FROM", Replace(Trim(mskOrgCodeFrom.Text), "-", "")) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(mskOrgCodeTo.Text) <> gConstOrgFormat Then
      mOrgCodeTo = mskOrgCodeTo.Text
      If Not SASDAddVar(gSASc, pSASD, "ORG_FULLCODE_TO", Replace(Trim(mskOrgCodeTo.Text), "-", "")) Then GoTo BEFORE_EXIT
   End If

   If cboPeriod.Text <> "" Then
      mPERIOD = cboPeriod.Text
         If Not SASDAddVar(gSASc, pSASD, "PAYMENT_PERIOD", cboPeriod.Text) Then GoTo BEFORE_EXIT
   End If

   If cboStatus.Text <> "" Then
      sTemp = ""
      If cboStatus.Text = CONST_ALL Then
         sTemp = "0"
      End If
      If cboStatus.Text = CONST_R_COMPLETE Then
         sTemp = "1"
      End If
      If cboStatus.Text = CONST_R_UN_COMPLETE Then
         sTemp = "2"
      End If
      If Not SASDAddVar(gSASc, pSASD, "STATUS", sTemp) Then GoTo BEFORE_EXIT
   Else
      Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "สถานะ", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboStatus.SetFocus
      GoTo BEFORE_EXIT
   End If

   AddVariable = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVariable")
   Err.Raise gErrhandler.LastErrNo, "AddVariable", gErrhandler.LastErrMsg
End Function


