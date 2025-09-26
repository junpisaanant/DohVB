VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS364 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   7110
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   11670
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   1770
         TabIndex        =   10
         Top             =   6630
         Width           =   1095
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "พิมพ์"
         Height          =   375
         Left            =   120
         TabIndex        =   9
         Top             =   6570
         Width           =   1455
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   10110
         TabIndex        =   13
         Top             =   6570
         Width           =   1335
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   4740
         Left            =   90
         TabIndex        =   17
         Top             =   1740
         Width           =   11460
         Begin GridEX20.GridEX grdEX 
            Height          =   4695
            Left            =   60
            TabIndex        =   8
            Top             =   0
            Width           =   11340
            _ExtentX        =   20003
            _ExtentY        =   8281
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
            FormatStyle(1)  =   "frmACCS364.frx":0000
            FormatStyle(2)  =   "frmACCS364.frx":015C
            FormatStyle(3)  =   "frmACCS364.frx":020C
            FormatStyle(4)  =   "frmACCS364.frx":02C0
            FormatStyle(5)  =   "frmACCS364.frx":0398
            FormatStyle(6)  =   "frmACCS364.frx":0450
            ImageCount      =   0
            PrinterProperties=   "frmACCS364.frx":0530
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1545
         Left            =   150
         TabIndex        =   15
         Top             =   120
         Width           =   11355
         Begin VB.CommandButton cmdFindReq_no 
            Caption         =   "..."
            Height          =   315
            Left            =   4320
            TabIndex        =   4
            Top             =   660
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrg 
            Caption         =   "..."
            Height          =   315
            Left            =   2415
            TabIndex        =   1
            Top             =   240
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9780
            TabIndex        =   6
            Top             =   255
            Width           =   1335
         End
         Begin VB.CommandButton cmdCancel 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9780
            TabIndex        =   7
            Top             =   690
            Width           =   1335
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2835
            TabIndex        =   2
            Top             =   255
            Width           =   6105
            _ExtentX        =   10769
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
            Left            =   1650
            TabIndex        =   0
            Top             =   255
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtReq_no 
            Height          =   315
            Left            =   1650
            TabIndex        =   3
            Top             =   660
            Width           =   2595
            _ExtentX        =   4577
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
         Begin EMS.SmartTextBox txtRef_doc_no 
            Height          =   315
            Left            =   1650
            TabIndex        =   5
            Top             =   1050
            Width           =   2595
            _ExtentX        =   4577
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
         Begin VB.Label lblRef_doc_no 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่เอกสารอ้างอิง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   315
            TabIndex        =   21
            Top             =   1080
            Width           =   1275
         End
         Begin VB.Label lblRef_doc_no_d 
            BackColor       =   &H00FFFFFF&
            Caption         =   "(เลขที่ พ.1-28, เลขที่ใบสำคัญจ่าย, เลขที่บันทึกขอถอนคืนเงินฯ)"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4305
            TabIndex        =   20
            Top             =   1080
            Width           =   5565
         End
         Begin VB.Label lblReq_no 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ฎีกา"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   870
            TabIndex        =   19
            Top             =   690
            Width           =   720
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   870
            TabIndex        =   16
            Top             =   285
            Width           =   720
         End
      End
      Begin MSComDlg.CommonDialog cmdDialog 
         Left            =   9180
         Top             =   6540
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         Filter          =   "*.txt"
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   615
         Left            =   1680
         TabIndex        =   18
         Top             =   6420
         Width           =   6915
         Begin VB.CommandButton cmdToFile 
            Caption         =   "..."
            Height          =   315
            Left            =   6420
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   180
            Width           =   375
         End
         Begin EMS.SmartTextBox txtToFile 
            Height          =   315
            Left            =   1230
            TabIndex        =   11
            Top             =   180
            Width           =   5100
            _ExtentX        =   8996
            _ExtentY        =   556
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
      End
   End
End
Attribute VB_Name = "frmACCS364"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS364"
Private Const SCREEN_ID = "ACCS364"
Private Const TITLE_NAME = "ติดตามการขอเบิกเงิน"
Private CountAct As Long
Private Const FilterPic = "Text (*.txt)|*.txt"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private sOrgCode As String
Private sOrgID As String
Private sOrgName As String

Private mRefNo As String
Private mRegId As String
Private mClsOrg As clsOrg

Private Enum COL
   ORDER_NO
   WORK_STEP
   WORK_DATE
   WORK_TIME
   USER_NAME
   Remark
   count
End Enum

Dim blnEOF As Boolean

Public Property Let p_REG_NO(p_REG_NO As String)
   mRegId = p_REG_NO
End Property

Public Property Let p_REF_NO(p_REF_NO As String)
   mRefNo = p_REF_NO
End Property

Public Property Let P_ORG_ID(P_ORG_ID As String)
   sOrgID = P_ORG_ID
End Property
Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      Call SetLoadFrame(True, True)
'      cmdToFile.Enabled = True
'      txtToFile.Locked = False
'      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      Call SetLoadFrame(True, False)
'      cmdToFile.Enabled = True
'      txtToFile.Text = ""
'      txtToFile.Locked = True
   End If
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField

   If gUser.ORG_CENTER <> "Y" Then
      mskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
      txtOrgName.Text = gUser.ORG_NAME
   End If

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

Private Sub cmdFindOrg_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call OnCmdOrgClick(mskOrg, txtOrgName, mClsOrg)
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   Set mClsOrg = New clsOrg
   If Trim$(mskOrg.Text) = gConstOrgFormat Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOrg.Caption, "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskOrg.Visible And mskOrg.Enabled Then mskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtReq_no.Text) = "" And Trim$(txtRef_doc_no.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "เลขที่ฎีกาหรือเลขที่เอกสารอ้างอิง", "โปรดระบุ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtReq_no.Visible And txtReq_no.Enabled Then txtReq_no.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Trim$(mskOrg.Text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg) Then
         txtOrgName.Text = mClsOrg.ORG_NAME
         mskOrg.Text = mClsOrg.ORG_FULLCODE
         sOrgID = mClsOrg.ORG_ID
      Else
         mskOrg.Text = gConstOrgFormat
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

Private Sub SetLoadFrame(pEnable As Boolean, pCheck As Boolean)
   chkToFile.Enabled = pEnable
   If Not pEnable Then
      chkToFile.value = pEnable
   End If
   cmdToFile.Enabled = pCheck
   'txtToFile.Enabled = pCheck
   txtToFile.Locked = Not pCheck
   If pCheck Then
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      txtToFile.Text = ""
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
   Next obj
   chkToFile.value = 0
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdPrint.Enabled = False
   Call SetLoadFrame(False, False)
   'chkToFile.Enabled = False
   'Frame2.Enabled = False
   'chkToFile.Enabled = False
   'cmdToFile.Enabled = False

   mLock.UnlockUI: If mskOrg.Enabled Then mskOrg.SetFocus
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub


Private Sub cmdFindReq_no_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS302s
Set frm = New frmACCS302s
   If GetOrg_Acc(mClsOrg, mskOrg) Then
      mskOrg.Text = mClsOrg.ORG_FULLCODE
      txtOrgName.Text = mClsOrg.ORG_NAME
   Else
      mskOrg.Text = gConstOrgFormat
      txtOrgName.Text = ""
      GoTo BEFORE_EXIT
   End If
   frm.P_FROM_SEARCH = True
   frm.P_ORG_CODE = mClsOrg.ORG_FULLCODE
   frm.P_ORG_ID = mClsOrg.ORG_ID
   frm.P_ORG_NAME = mClsOrg.ORG_NAME
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtReq_no.Text = frm.gREQ_NO
      txtRef_doc_no.Text = frm.gREF_DOC_NO
      mLock.UnlockUI
      If txtReq_no.Enabled Then txtReq_no.SetFocus
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdPrint.Enabled = False
   'chkToFile.value = False
   'Frame2.Enabled = False
   'chkToFile.Enabled = False
   'cmdToFile.Enabled = chkToFile.value
   Call SetLoadFrame(False, False)
   
BEFORE_EXIT:
   Unload frm
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   
   Dim mErrCode As Long
   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   cls.set_CONDITION = "หน่วยงาน : " & mClsOrg.ORG_FULLCODE & " " & mClsOrg.ORG_NAME & IIf(Len(Trim$(txtReq_no.Text)) > 0, " เลขที่ฎีกา : " & txtReq_no.Text, "") & IIf(Len(Trim$(txtRef_doc_no.Text)) > 0, " เลขที่เอกสารอ้างอิง : " & txtRef_doc_no.Text, "")
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT
    
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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
   
   If Not ValidateData Then GoTo BEFORE_EXIT

   If LoadData() Then
      'Frame2.Enabled = True
      cmdPrint.Enabled = True
      'cmdToFile.Enabled = False
      'chkToFile.Enabled = False
      Call SetLoadFrame(True, False)
      
   Else
      mCArray.Clear
      mCGridEX.Rebind
      Call SetLoadFrame(False, False)
      GoTo BEFORE_EXIT
   End If
   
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


Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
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
   sOrgID = gUser.ORG_ID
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
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID

   Call InitForm_Style(Me, True, True)
   Call initGrid
'   chkToFile.Enabled = False
'   cmdToFile.Enabled = False
   cmdPrint.Enabled = False
   'Frame2.Enabled = False
   Call SetLoadFrame(False, False)
   
   txtOrgName.Text = gUser.ORG_NAME
   mskOrg.Text = gUser.Org_Code & "-" & gUser.Org_SubCode

   If gUser.ORG_CENTER <> "Y" Then
      mskOrg.Enabled = False
      txtOrgName.Enabled = False
      cmdFindOrg.Enabled = False
   End If
   
      
   If mRegId <> "" Or mRefNo <> "" Then
      txtReq_no.Text = mRegId
      txtRef_doc_no.Text = mRefNo
      If Not ValidateData Then GoTo BEFORE_EXIT
      
      If LoadData() Then
         'Frame2.Enabled = True
         cmdPrint.Enabled = True
         'chkToFile.Enabled = True
         Call SetLoadFrame(True, False)
      Else
         mCArray.Clear
         mCGridEX.Rebind
         Call SetLoadFrame(False, False)
         GoTo BEFORE_EXIT
      End If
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
   Call Grid_Init_Default(grdEX, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นตอนการดำเนินงาน", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เวลา", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้ใช้", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
   m_TotalWidth = 17
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(6)
   Call mCGridEX.InitObject(grdEX, mCArray, , False)


   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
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
   
     pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Trim$(sOrgID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REQ_NO", Trim$(txtReq_no.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", Trim$(txtRef_doc_no.Text)) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A3_SrhTagRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls.SetValue(COL.ORDER_NO, "ORDER_NO")
   Call cls.SetValue(COL.WORK_STEP, "WORK_STEP")
   Call cls.SetValue(COL.WORK_DATE, "WORK_DATE")
   Call cls.SetValue(COL.WORK_TIME, "WORK_TIME")
   Call cls.SetValue(COL.USER_NAME, "CREATE_USER")
   Call cls.SetValue(COL.Remark, "REMARK")
   
   mCArray.Clear
   ReDim pData(COL.count) As String
   For i = 0 To Rowcount - 1
      pData(COL.ORDER_NO) = cls.GetValue(COL.ORDER_NO)
      pData(COL.WORK_STEP) = cls.GetValue(COL.WORK_STEP)
      pData(COL.WORK_DATE) = ThaiDate(cls.GetValue(COL.WORK_DATE))
      pData(COL.WORK_TIME) = cls.GetValue(COL.WORK_TIME)
      pData(COL.USER_NAME) = cls.GetValue(COL.USER_NAME)
      pData(COL.Remark) = cls.GetValue(COL.Remark)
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
   Set frmACCS364 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
   txtOrgName.Text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   txtReq_no.Text = ""
   'txtToFile.Text = ""
   cmdPrint.Enabled = False
   'chkToFile.value = False
   'cmdToFile.Enabled = False
   'Frame2.Enabled = False
   Call SetLoadFrame(False, False)
      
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
   Set mClsOrg = New clsOrg
   If Not Trim$(mskOrg.Text) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg) Then
         txtOrgName.Text = mClsOrg.ORG_NAME
         mskOrg.Text = mClsOrg.ORG_FULLCODE
         sOrgID = mClsOrg.ORG_ID
      Else
         GoTo BEFORE_EXIT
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

Private Sub txtRef_doc_no_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   'txtToFile.Text = ""
   cmdPrint.Enabled = False
   'chkToFile.value = False
   'cmdToFile.Enabled = False
   'Frame2.Enabled = False
   Call SetLoadFrame(False, False)
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRef_doc_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRef_doc_no_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRef_doc_no)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRef_doc_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReq_no_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   'txtToFile.Text = ""
   cmdPrint.Enabled = False
   'chkToFile.value = False
   'cmdToFile.Enabled = chkToFile.value
   'Frame2.Enabled = False
   Call SetLoadFrame(False, False)
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReq_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtReq_no_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtReq_no)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtReq_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReq_no_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not AccValidate_Lengh(txtReq_no.Text, "เลขที่ฎีกา", 1, 20, True, True) Then
      mLock.UnlockUI
      If txtReq_no.Enabled Then txtReq_no.SetFocus
      Exit Sub
   End If
   If Not GetRequest Then
      mLock.UnlockUI
      If txtReq_no.Enabled Then txtReq_no.SetFocus
      GoTo BEFORE_EXIT
   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtReq_no_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetRequest() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim RefReq As String
   
   GetRequest = False
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "REQ_NO", Trim$(txtReq_no.Text)) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Trim$(sOrgID)) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, "A3_GetRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
         
   If Not SASDShow_Return_Get(gSaSc, rcode) Then: GoTo BEFORE_EXIT

   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   RefReq = SASDGetValue(gSaSc, rcode, "REQ_REF")
   If RefReq = "1" Then
      txtRef_doc_no.Text = SASDGetValue(gSaSc, rcode, "F128_NO")
   ElseIf RefReq = "2" Then
      txtRef_doc_no.Text = SASDGetValue(gSaSc, rcode, "PV_NO")
   ElseIf RefReq = "3" Then
      txtRef_doc_no.Text = SASDGetValue(gSaSc, rcode, "WD_DOC_NO")
   End If
   
   
   GetRequest = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetRequest")
   Err.Raise gErrhandler.LastErrNo, "GetRefReq", gErrhandler.LastErrMsg
End Function
