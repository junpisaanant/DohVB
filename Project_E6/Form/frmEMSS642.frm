VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmEMSS642 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7485
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11880
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7485
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "สืบค้นสรุปใบสั่งซื้อ/ใบสั่งจ้าง (พ.1-28)"
      Height          =   6465
      Left            =   0
      TabIndex        =   17
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1590
         Left            =   120
         TabIndex        =   26
         Top             =   15
         Width           =   11490
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   19
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   18
            Top             =   0
            Width           =   0
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   435
            Left            =   9660
            TabIndex        =   10
            Top             =   750
            Width           =   1395
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   435
            Left            =   9660
            TabIndex        =   9
            Top             =   255
            Width           =   1395
         End
         Begin VB.CheckBox chkORGOption 
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงานภายใต้สังกัด"
            Height          =   255
            Left            =   7650
            TabIndex        =   2
            Top             =   300
            Width           =   1875
         End
         Begin VB.CommandButton cmdOrgID 
            Caption         =   "..."
            Height          =   300
            Left            =   2730
            Style           =   1  'Graphical
            TabIndex        =   1
            Top             =   300
            Width           =   330
         End
         Begin VB.CommandButton cmdDateFrom 
            Height          =   300
            Left            =   3120
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   1035
            Width           =   375
         End
         Begin VB.CommandButton cmdDateTo 
            Height          =   300
            Left            =   5490
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   1035
            Width           =   375
         End
         Begin VB.CommandButton cmdOrgIdTo 
            Caption         =   "..."
            Height          =   300
            Left            =   2715
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   660
            Width           =   330
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   3090
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   300
            Width           =   4230
            _ExtentX        =   7461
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
         Begin MSMask.MaskEdBox mskDateFrom 
            Height          =   300
            Left            =   2040
            TabIndex        =   5
            Top             =   1035
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDateTo 
            Height          =   300
            Left            =   4410
            TabIndex        =   7
            Top             =   1035
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   300
            Left            =   2040
            TabIndex        =   0
            Top             =   300
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCodeTo 
            Height          =   300
            Left            =   2040
            TabIndex        =   3
            Top             =   660
            Width           =   660
            _ExtentX        =   1164
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgNameTo 
            Height          =   315
            Left            =   3090
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   660
            Width           =   4230
            _ExtentX        =   7461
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
         Begin VB.Label Label0 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   360
            TabIndex        =   25
            Top             =   300
            Width           =   1575
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.1-28 ตั้งแต่"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   4
            Left            =   660
            TabIndex        =   24
            Top             =   1035
            Width           =   1275
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   5
            Left            =   4110
            TabIndex        =   23
            Top             =   1035
            Width           =   180
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   450
            TabIndex        =   22
            Top             =   660
            Width           =   1485
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4755
         Left            =   90
         TabIndex        =   11
         Top             =   1680
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   8387
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         TabKeyBehavior  =   1
         HeaderStyle     =   2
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS642.frx":0000
         FormatStyle(2)  =   "frmEMSS642.frx":015C
         FormatStyle(3)  =   "frmEMSS642.frx":020C
         FormatStyle(4)  =   "frmEMSS642.frx":02C0
         FormatStyle(5)  =   "frmEMSS642.frx":0398
         FormatStyle(6)  =   "frmEMSS642.frx":0450
         FormatStyle(7)  =   "frmEMSS642.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS642.frx":0550
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   435
      Left            =   10035
      TabIndex        =   16
      Top             =   6600
      Width           =   1395
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   435
      Left            =   120
      TabIndex        =   12
      Top             =   6600
      Width           =   1395
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1590
      TabIndex        =   27
      Top             =   6510
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H80000005&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   13
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5520
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1170
         TabIndex        =   14
         Top             =   180
         Width           =   4305
         _ExtentX        =   7594
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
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
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7710
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11880
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS642"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
 
Private mLock As clsLockUI
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mClsReport As ClsReport

Private Const FilterPic = "CSV(*.csv)|*.csv|Text (*.txt)|*.txt"
Private mErrCode As Long

Private Const MODULE_NAME = "frmEMSS642"
Private Const TITLE_NAME = "สืบค้นสรุปใบสั่งซื้อ/ใบสั่งจ้าง (พ.1-28)"
Private Const SCREEN_ID = "EMSS642"

Private Const CONST_COL_COUNT = 16
Private Const CONST_ORG_ID = 0
Private Const CONST_ORG_CODE = 1
Private Const CONST_ORG_SUB_CODE = 2
Private Const CONST_ORG_NAME = 3
Private Const CONST_COUNT_REPAIR = 4
Private Const CONST_PRICE_REPAIR = 5
Private Const CONST_COUNT_STOCK = 6
Private Const CONST_PRICE_STOCK = 7
Private Const CONST_COUNT_W_HOUSE = 8
Private Const CONST_PRICE_W_HOUSE = 9
Private Const CONST_COUNT_EMPLOY = 10
Private Const CONST_PRICE_EMPLOY = 11
Private Const CONST_COUNT_OTHER_ORG = 12
Private Const CONST_PRICE_OTHER_ORG = 13
Private Const CONST_COUNT_TOTAL = 14
Private Const CONST_PRICE_TOTAL = 15
Private BUDGET_EQUIP_TYPE As String
Private Org_Code As String
Private ORG_CODE_TO As String

Private Sub chkORGOption_Click()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkORGOption_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   Call ClearField
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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
      If TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
   Next
   
   mskOrgCode.Text = gConstOrgFormat
   mskOrgCodeTo.Text = gConstOrgFormat
   mskDateFrom.Text = gConstMskDate
   mskDateTo.Text = gConstMskDate
   chkORGOption.value = 0
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI
   mskOrgCode.SetFocus

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub cmdDateFrom_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDateFrom)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDateFrom_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDateTo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDateTo)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDateTo_Click")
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
   Set frmEMSS642 = Nothing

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

Private Sub cmdOrgID_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Frm As frmEMSS640
   Dim sData As String

   Set Frm = New frmEMSS640
   Frm.gService_Type = "D"
   Load Frm
   Frm.Show vbModal
   
   If Not Frm.SelectCancel Then
      Org_Code = Frm.gORG_ID
      sData = Frm.gORG_CODE & Frm.gORG_SUBCODE
      mskOrgCode.Text = Format_OrgAddress(sData)
      txtOrgName.Text = Frm.gORG_NAME
   End If
   mLock.UnlockUI
   mskOrgCode.SetFocus
   Unload Frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgIDTo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim Frm As frmEMSS640
   Dim sData As String

   Set Frm = New frmEMSS640
   Frm.gService_Type = "D"
   Load Frm
   Frm.Show vbModal
   
   If Not Frm.SelectCancel Then
      ORG_CODE_TO = Frm.gORG_ID
      sData = Frm.gORG_CODE & Frm.gORG_SUBCODE
      mskOrgCodeTo.Text = Format_OrgAddress(sData)
      txtOrgNameTo.Text = Frm.gORG_NAME
   End If
   mLock.UnlockUI
   mskOrgCode.SetFocus
   Unload Frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgIdTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim errcode As Long
   Dim strdateFr As String
   Dim strdateTo As String

   Load frmPreview

   Set mClsReport = New clsRptEMSR606

   If txtOrgName.Text <> "" Then
      Call mClsReport.AddParam(Org_Code, "FROM_ORG_CODE")
      Call mClsReport.AddParam(mskOrgCode.Text, "FROM_ORG_FULL_CODE")
      Call mClsReport.AddParam(txtOrgName.Text, "FROM_ORG_FULL_NAME")
   Else
      Call mClsReport.AddParam("", "FROM_ORG_CODE")
      Call mClsReport.AddParam("", "FROM_ORG_FULL_CODE")
      Call mClsReport.AddParam("", "FROM_ORG_FULL_NAME")
   End If

   If txtOrgNameTo.Text <> "" Then
      Call mClsReport.AddParam(ORG_CODE_TO, "TO_ORG_CODE")
      Call mClsReport.AddParam(mskOrgCodeTo.Text, "TO_ORG_FULL_CODE")
      Call mClsReport.AddParam(txtOrgNameTo.Text, "TO_ORG_FULL_NAME")
   Else
      Call mClsReport.AddParam("", "TO_ORG_CODE")
      Call mClsReport.AddParam("", "TO_ORG_FULL_CODE")
      Call mClsReport.AddParam("", "TO_ORG_FULL_NAME")
   End If

   strdateFr = mskDateFrom.Text
   strdateTo = mskDateTo.Text
   
   If strdateFr <> gConstMskDate Then       ' date from
      Call mClsReport.AddParam(DateDMY2YMD(strdateFr), "FROM_DATE")
   Else
      Call mClsReport.AddParam("", "FROM_DATE")
   End If
   If strdateTo <> gConstMskDate Then       ' date to
      Call mClsReport.AddParam(DateDMY2YMD(strdateTo), "TO_DATE")
   Else
      Call mClsReport.AddParam("", "TO_DATE")
   End If
   
   
   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mArray
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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

   Screen.MousePointer = vbHourglass
   
   If Not ValidateData Then
      mArray.Clear
      mGridEX.Rebind
      GoTo BEFORE_EXIT
   End If

   If Not LoadData Then
      mArray.Clear
      mGridEX.Rebind
      cmdPrint.Enabled = False
      chkToFile.value = False
      Frame3.Enabled = False
   Else
      cmdToFile.Enabled = False
      cmdPrint.Enabled = True
      Frame3.Enabled = True
      mLock.UnlockUI
      grdData.SetFocus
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

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String

   
   Dim pData() As String
   Dim i As Long, RowCnt As Long
   Dim lRows As Long, lCols As Long
   Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
            
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT


   
   If chkORGOption.value = 1 Then
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", gSTATUS_OK) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", gSTATUS_CANCEL) Then GoTo BEFORE_EXIT
   End If
   
   Org_Code = Replace(mskOrgCode.Text, "-", "")
   ORG_CODE_TO = Replace(mskOrgCodeTo.Text, "-", "")
   
   If Trim$(txtOrgName.Text) <> "" And Trim$(txtOrgNameTo.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", Org_Code) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", ORG_CODE_TO) Then GoTo BEFORE_EXIT
   ElseIf (txtOrgName.Text) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", Org_Code) Then GoTo BEFORE_EXIT
   End If

  
   If mskDateFrom.Text <> gConstMskDate And mskDateTo.Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_DATE", DateDMY2YMD(Trim$(mskDateFrom.Text))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "TO_DATE", DateDMY2YMD(Trim$(mskDateTo.Text))) Then GoTo BEFORE_EXIT
   ElseIf mskDateFrom.Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_DATE", DateDMY2YMD(Trim$(mskDateFrom.Text))) Then GoTo BEFORE_EXIT
   End If
      
   
   If Not CallService(gSaSc, "E6_SrhF128", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then
      blnFlagOverLimitRows = True
   ElseIf val(sData) = RET_INVALID_PRECONDITION Then
      MsgBox "ไม่สามารถแสดงข้อมูลได้ เนื่องจาก" & vbNewLine & "สืบค้นได้เฉพาะศูนย์เครื่องจักรกลภายใต้สายบังคับบัญชา" & vbNewLine & "และศูนย์เครื่องจักรกลตนเองเท่านั้น", vbExclamation, MSG_TITLE_EXCLAMATION
   ElseIf Not SASDShow_Return_Get(gSaSc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   mArray.Clear
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   RowCnt = val(sData)
   
   ReDim pData(CONST_COL_COUNT - 1) As String

   For lRows = 0 To RowCnt - 1
      lCols = 1
      sData = SASDGetValue_Array(gSaSc, rcode, "RECORD", lRows)
      pData(CONST_ORG_ID) = GetParam(sData, lCols, bEOF)
      pData(CONST_ORG_CODE) = GetParam(sData, lCols, bEOF)
      pData(CONST_ORG_SUB_CODE) = GetParam(sData, lCols, bEOF)
      pData(CONST_ORG_NAME) = GetParam(sData, lCols, bEOF)
      pData(CONST_COUNT_REPAIR) = Format_Number(GetParam(sData, lCols, bEOF), 0)
      pData(CONST_PRICE_REPAIR) = Format_Number(GetParam(sData, lCols, bEOF))
      pData(CONST_COUNT_STOCK) = Format_Number(GetParam(sData, lCols, bEOF), 0)
      pData(CONST_PRICE_STOCK) = Format_Number(GetParam(sData, lCols, bEOF))
      pData(CONST_COUNT_W_HOUSE) = Format_Number(GetParam(sData, lCols, bEOF), 0)
      pData(CONST_PRICE_W_HOUSE) = Format_Number(GetParam(sData, lCols, bEOF))
      pData(CONST_COUNT_EMPLOY) = Format_Number(GetParam(sData, lCols, bEOF), 0)
      pData(CONST_PRICE_EMPLOY) = Format_Number(GetParam(sData, lCols, bEOF))
      pData(CONST_COUNT_OTHER_ORG) = Format_Number(GetParam(sData, lCols, bEOF), 0)
      pData(CONST_PRICE_OTHER_ORG) = Format_Number(GetParam(sData, lCols, bEOF))
      pData(CONST_COUNT_TOTAL) = Format_Number(CDbl(pData(CONST_COUNT_REPAIR)) + CDbl(pData(CONST_COUNT_STOCK)) + _
                                 CDbl(pData(CONST_COUNT_W_HOUSE)) + CDbl(pData(CONST_COUNT_EMPLOY)) + _
                                 CDbl(pData(CONST_COUNT_OTHER_ORG)), 0)
      pData(CONST_PRICE_TOTAL) = Format_Number(CDbl(pData(CONST_PRICE_REPAIR)) + CDbl(pData(CONST_PRICE_STOCK)) + _
                                 CDbl(pData(CONST_PRICE_W_HOUSE)) + CDbl(pData(CONST_PRICE_EMPLOY)) + _
                                 CDbl(pData(CONST_PRICE_OTHER_ORG)))
      mArray.Add pData
      If bEOF Then Exit For
   Next lRows
      
   mGridEX.Rebind
   
   LoadData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function ValidateData() As Boolean
Dim sOrgCode As String, sOrgSubCode As String
On Error GoTo ErrHandle

   ValidateData = False

   
   
   
      If txtOrgName.Text = "" Then
      If mskOrgCode.Text <> gConstOrgFormat Then
         Call SplitOrg_Code(mskOrgCode.Text, sOrgCode, sOrgSubCode)
         mskOrgCode.Text = sOrgCode & "-" & sOrgSubCode
         If Not Validate_MskOrgAddress(mskOrgCode, True, "รหัสศูนย์เครื่องจักรกล จาก") Then
            mLock.UnlockUI
            If mskOrgCode.Enabled Then mskOrgCode.SetFocus
               GoTo BEFORE_EXIT
         Else
            If Not GetOrg_ID(mskOrgCode, "รหัสศูนย์เครื่องจักรกล จาก", txtOrgName) Then
               mLock.UnlockUI
               If mskOrgCode.Enabled Then mskOrgCode.SetFocus
                  GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If


   If txtOrgNameTo.Text = "" Then
      If mskOrgCodeTo.Text <> gConstOrgFormat Then
         Call SplitOrg_Code(mskOrgCodeTo.Text, sOrgCode, sOrgSubCode)
         mskOrgCodeTo.Text = sOrgCode & "-" & sOrgSubCode
         If Not Validate_MskOrgAddress(mskOrgCodeTo, True, "รหัสศูนย์เครื่องจักรกล ถึง") Then
            mLock.UnlockUI
            If mskOrgCodeTo.Enabled Then mskOrgCodeTo.SetFocus
               GoTo BEFORE_EXIT
         Else
            If Not GetOrg_ID(mskOrgCodeTo, "รหัสศูนย์เครื่องจักรกล ถึง", txtOrgNameTo) Then
               mLock.UnlockUI
               If mskOrgCodeTo.Enabled Then mskOrgCodeTo.SetFocus
                  GoTo BEFORE_EXIT
            End If
         End If
      ElseIf mskOrgCode.Text <> gConstOrgFormat Then
         mskOrgCodeTo.Text = mskOrgCode.Text
         If Not GetOrg_ID(mskOrgCodeTo, "รหัสศูนย์เครื่องจักรกล ถึง", txtOrgNameTo) Then
            mLock.UnlockUI
            If mskOrgCodeTo.Enabled Then mskOrgCodeTo.SetFocus
               GoTo BEFORE_EXIT
         End If
      End If
   End If

  
     
   If Trim$(mskOrgCodeTo.Text) <> gConstOrgFormat Then
      If Trim$(mskOrgCode.Text) = gConstOrgFormat Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         mskOrgCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   
   If Not modUtil.CheckOrgFromTo(mskOrgCode.Text, mskOrgCodeTo.Text, " รหัสศูนย์เครื่องจักรกล ", " รหัสศูนย์เครื่องจักรกล (ถึง) ") Then
      mLock.UnlockUI
      mskOrgCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDateFrom.Text, , , "ตั้งแต่วันที่", , False) Then
      mLock.UnlockUI
      mskDateFrom.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDateTo.Text, , , "ถึง", , False) Then
      mLock.UnlockUI
      mskDateTo.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not CheckDateFromTo(mskDateFrom.Text, mskDateTo.Text, "ตั้งแต่วันที่", "ถึง") Then
      mLock.UnlockUI
      If mskDateFrom.Enabled Then
         mskDateFrom.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function



Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

'   Call SelectFile
'   DoEvents
'   frmMain.cStatusBar1.FormNo = SCREEN_ID
'   frmMain.lblScreenName.Caption = TITLE_NAME
   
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

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

  Call InitForm_Style(Me, True, True, True)
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
   
   Call InitGrid
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   cmdDateFrom.Picture = LoadResPicture("CALENDAR", 0)
   cmdDateTo.Picture = LoadResPicture("CALENDAR", 0)
   
   mskOrgCode.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.Org_Name
   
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


Private Function LoadDataOrg(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim sData As String
   Dim sDataOrg As String
   Dim aData(1) As String
   LoadDataOrg = False

   sDataOrg = Format_OrgAddress(txt.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT
   
   If txt.Name = mskOrgCode.Name Then
      Org_Code = gSaSc.SASDGetValue(rcode, "ORG_CODE") & gSaSc.SASDGetValue(rcode, "ORG_SUBCODE")
   ElseIf txt.Name = mskOrgCodeTo.Name Then
      ORG_CODE_TO = gSaSc.SASDGetValue(rcode, "ORG_CODE") & gSaSc.SASDGetValue(rcode, "ORG_SUBCODE")
   End If
   
   txtName.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function

Private Sub mskDateFrom_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDateFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateTo_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDateTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change()
On Error GoTo ErrHandle

   txtOrgName.Text = ""
   Call ClearGrid

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCode)
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      If mskOrgCode = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgCode, , "ศูย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgCode.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCode, txtOrgName, "รหัสศูนย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgCode.SetFocus: GoTo BEFORE_EXIT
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
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSaSc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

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


Private Sub mskOrgCodeTo_Change()
On Error GoTo ErrHandle
   
   txtOrgNameTo.Text = ""
   Call ClearGrid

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
   Call SetHighLightMaskEdBox(mskOrgCode)
   Exit Sub
ErrHandle:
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
   
   If KeyCode = 13 Then
      If mskOrgCodeTo = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgCodeTo, , "ศูย์เครื่องจักรกล (ถึง)") Then mLock.UnlockUI: mskOrgCodeTo.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCodeTo, txtOrgNameTo, "รหัสศูนย์เครื่องจักรกล (ถึง)") Then mLock.UnlockUI: mskOrgCodeTo.SetFocus: GoTo BEFORE_EXIT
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

Private Sub InitGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long


   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน (ซื้อเพื่อซ่อม)", 7, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา (ซื้อเพื่อซ่อม)", 7, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน (ซื้อเพื่อเข้าคลังพัสดุ)", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา (ซื้อเพื่อเข้าคลังพัสดุ)", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน (ซื้อเพื่อเเข้าโรงงาน)", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา (ซื้อเพื่อเข้าโรงงาน)", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน (ขอจ้าง)", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา (ขอจ้าง)", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน (ซื้อข้ามศูนย์เครื่องจักรกล)", 12, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา (ซื้อข้ามศูนย์เครื่องจักรกล)", 12, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน (รวม)", 5, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคา (รวม)", 10, jgexAlignRight)

   m_TotalWidth = 49

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(grdData, mArray, , True)


   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName
   
   If PathName = "" Then
      txtToFile.Text = ""
      txtToFile.Locked = True
      chkToFile.value = Unchecked
      cmdToFile.Enabled = False
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub
Private Function ClearGrid()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

