VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmEMSS198 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7245
   ClientLeft      =   570
   ClientTop       =   3045
   ClientWidth     =   11805
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7245
   ScaleWidth      =   11805
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   555
      Left            =   1470
      TabIndex        =   27
      Top             =   6540
      Width           =   6045
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5400
         TabIndex        =   16
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   15
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1200
         TabIndex        =   28
         Top             =   180
         Width           =   4020
         _ExtentX        =   7091
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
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
   Begin GridEX20.GridEX GridDetail 
      Height          =   4155
      Left            =   90
      TabIndex        =   13
      Top             =   2370
      Width           =   11625
      _ExtentX        =   20505
      _ExtentY        =   7329
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS198.frx":0000
      FormatStyle(2)  =   "frmEMSS198.frx":015C
      FormatStyle(3)  =   "frmEMSS198.frx":020C
      FormatStyle(4)  =   "frmEMSS198.frx":02C0
      FormatStyle(5)  =   "frmEMSS198.frx":0398
      FormatStyle(6)  =   "frmEMSS198.frx":0450
      FormatStyle(7)  =   "frmEMSS198.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS198.frx":0550
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2160
      Left            =   90
      TabIndex        =   18
      Top             =   45
      Width           =   11625
      Begin VB.CommandButton cmdDoh_id 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   8055
         Style           =   1  'Graphical
         TabIndex        =   31
         TabStop         =   0   'False
         Top             =   1740
         Width           =   315
      End
      Begin VB.CommandButton cmdDoh_id 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   3375
         Style           =   1  'Graphical
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   1740
         Width           =   315
      End
      Begin VB.ComboBox cboUseFlag 
         Height          =   315
         ItemData        =   "frmEMSS198.frx":0728
         Left            =   6690
         List            =   "frmEMSS198.frx":072A
         TabIndex        =   8
         Top             =   1380
         Width           =   2625
      End
      Begin VB.ComboBox cboNewFlag 
         Height          =   315
         ItemData        =   "frmEMSS198.frx":072C
         Left            =   2010
         List            =   "frmEMSS198.frx":072E
         TabIndex        =   7
         Top             =   1380
         Width           =   2625
      End
      Begin VB.CommandButton cmdMake_id 
         Caption         =   "..."
         Height          =   300
         Left            =   2790
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   645
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   5565
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   270
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   3315
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   270
         Width           =   315
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10260
         TabIndex        =   12
         Top             =   615
         Width           =   1305
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10260
         TabIndex        =   11
         Top             =   255
         Width           =   1305
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   2025
         TabIndex        =   0
         Top             =   270
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   4275
         TabIndex        =   2
         Top             =   270
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtMakeCode 
         Height          =   315
         Left            =   2010
         TabIndex        =   4
         Top             =   645
         Width           =   735
         _ExtentX        =   1296
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   3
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
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   3210
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   645
         Width           =   6555
         _ExtentX        =   11562
         _ExtentY        =   556
         BackColor       =   14737632
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         Locked          =   -1  'True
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
      Begin EMS.SmartTextBox txtEngineNum 
         Height          =   315
         Left            =   6690
         TabIndex        =   6
         Top             =   1020
         Width           =   3075
         _ExtentX        =   5424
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
      Begin MSMask.MaskEdBox MskDohNo 
         Height          =   300
         Index           =   0
         Left            =   2025
         TabIndex        =   9
         Top             =   1740
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MskDohNo 
         Height          =   300
         Index           =   1
         Left            =   6705
         TabIndex        =   10
         Top             =   1740
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtModel 
         Height          =   315
         Left            =   2010
         TabIndex        =   5
         Top             =   1020
         Width           =   3075
         _ExtentX        =   5424
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   5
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
         BackColor       =   &H00FFFFFF&
         Caption         =   "รุ่นเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   690
         TabIndex        =   33
         Top             =   1020
         Width           =   1275
      End
      Begin VB.Label Label41 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกลที่นำไปใช้"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   4380
         TabIndex        =   32
         Top             =   1740
         Width           =   2250
      End
      Begin VB.Label Label41 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จากหมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   135
         TabIndex        =   30
         Top             =   1740
         Width           =   1830
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "การนำไปใช้งาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5505
         TabIndex        =   26
         Top             =   1380
         Width           =   1125
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องยนต์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5220
         TabIndex        =   25
         Top             =   1050
         Width           =   1410
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "เครื่องยนต์เก่า/ใหม่"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   570
         TabIndex        =   24
         Top             =   1410
         Width           =   1395
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ยี่ห้อเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   690
         TabIndex        =   23
         Top             =   645
         Width           =   1275
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   3840
         TabIndex        =   20
         Top             =   300
         Width           =   180
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "วันที่บันทึก"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   2
         Left            =   1005
         TabIndex        =   19
         Top             =   300
         Width           =   960
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   90
      TabIndex        =   14
      Top             =   6645
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   17
      Top             =   6645
      Width           =   1335
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   6105
      Top             =   75
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS198"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS198"
Private Const SCREEN_ID = "EMSS198"
Private Const TITLE_NAME = "สืบค้นหมายเลขเครื่องยนต์สำรอง"

Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mClsReport As clsReport
Private mErrCode As Long
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private Const CONS_DOH_OLD = 0
Private Const CONS_DOH_USE = 1

Private Enum COL
   seq = 0
   DOC_DATE
   EN_MAKE_NAME
   EN_MODEL
   ENGINE_NUM
   NEW_FLAG
   FROM_DOH_NO
   USE_FLAG
   USE_DOH_NO
   EN_RESERVE_ID
   count
End Enum
Private mDohId(0 To 1) As String



Private Sub cboNewFlag_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboNewFlag_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboUseFlag_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboUseFlag_Change")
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
      cmdToFile.enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.enabled = False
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   mskDate(0).Text = ClearMskEd(mskDate(0))
   mskDate(1).Text = ClearMskEd(mskDate(1))
   MskDohNo(0).Text = ClearMskEd(MskDohNo(0))
   MskDohNo(1).Text = ClearMskEd(MskDohNo(1))
   
   txtMakeCode.Text = ""
   txtMakeName.Text = ""
   txtModel.Text = ""
   txtEngineNum.Text = ""
   cboNewFlag.listindex = -1
   cboUseFlag.listindex = -1
   Call ClearGrid
   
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

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
Call ClickCalendar(mskDate(index))
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDoh_id_Click(index As Integer)
On Error GoTo ErrHandle
Dim frm As frmEMSS128
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT

   MskDohNo(index).Text = frm.DOH_NO
   Call GetDOH(frm.DOH_NO, gCurrBudgetEquipType, mDohId(index))
   
BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoh_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMake_id_Click()
On Error GoTo ErrHandle
  If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS130
   Set frm = New frmEMSS130
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal
   If frm.SelectCancel Then GoTo BEFORE_EXIT
   txtMakeCode.Text = frm.gBrandId
   txtMakeName.Text = frm.gBrandName
  

BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMake_id_Click")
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
Dim Errcode As Long

'#############  Load Form Preview ################
   Load frmPreview

   Set mClsReport = New clsRptEMSS198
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

'############# Preview Report ################
   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "CmdPrint_Click")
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
   If Not LoadData Then
      mArray.Clear
      mGridEX.Rebind
      cmdPrint.enabled = True 'just for print
      cmdToFile.enabled = False
      chkToFile.value = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      Frame3.enabled = False
   Else
      cmdPrint.enabled = True
      cmdToFile.enabled = False
      chkToFile.value = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      Frame3.enabled = True
      mLock.UnlockUI
      GridDetail.SetFocus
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

Private Sub cmdDohNo_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS128
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal

   Unload frm
   Screen.MousePointer = vbDefault
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDohNo_Click")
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


   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ClearGrid()
On Error GoTo ErrHandle

'   cmdPrint.enabled = False
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Function ClearData()
On Error GoTo ErrHandle
   mskDate(0).Text = gConstMskDate
   mskDate(1).Text = gConstMskDate
   txtMakeCode.Text = ""
   txtMakeName.Text = ""
   txtModel.Text = ""
   txtEngineNum.Text = ""
   cboNewFlag.listindex = -1
   cboUseFlag.listindex = -1
   Call ClearGrid
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   With cmdDate
     .Item(0).Picture = LoadResPicture("CALENDAR", 0)
     .Item(1).Picture = LoadResPicture("CALENDAR", 0)
   End With
   
   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call initGrid
   Call InitCombo
   
   MskDohNo(0).Mask = GetDohMask()
   MskDohNo(1).Mask = GetDohMask()

   cmdPrint.enabled = False
   Frame3.enabled = False
   
   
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

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing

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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set frmEMSS120 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub mskNum_id_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
 
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskNum_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub MskOrgid_from_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
 

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtCom_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtEng_name_eng_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   ' chkToFile.Value = False
   'txtToFile.Text = ""
   'txtToFile.Locked = True
   ' Frame3.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_name_eng_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Function InitCombo()
On Error GoTo ErrHandle
   
   cboNewFlag.AddItem ENGINE_STATUS_NEW_DESC
   cboNewFlag.AddItem ENGINE_STATUS_OLD_DESC
   
   cboUseFlag.AddItem ENGINE_STATUS_USE_Y_DESC
   cboUseFlag.AddItem ENGINE_STATUS_USE_N_DESC
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCombo")
   Err.Raise gErrhandler.LastErrNo, "InitCombo", gErrhandler.LastErrMsg
End Function
Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Call Grid_Init_Default(GridDetail, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่บันทึก", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อเครื่องยนต์", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่นเครื่องยนต์", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องยนต์", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เครื่องยนต์เก่า/ใหม่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จากหมายเลขเครื่องจักรกล", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "การนำไปใช้งาน", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกลที่นำไปใช้", 1, jgexAlignCenter)
   
   
   m_TotalWidth = 9
   
   Call CrateGrid(GridDetail, m_GXColumns, m_TotalWidth, 350)
   Call mArray.init(COL.count)
   Call mGridEX.InitObject(GridDetail, mArray, , False)
   
   GridDetail.Columns(COL.seq + 1).Width = 840
   GridDetail.Columns(COL.DOC_DATE + 1).Width = 1185
   GridDetail.Columns(COL.EN_MAKE_NAME + 1).Width = 1575
   GridDetail.Columns(COL.EN_MODEL + 1).Width = 1740
   GridDetail.Columns(COL.ENGINE_NUM + 1).Width = 1755
   GridDetail.Columns(COL.NEW_FLAG + 1).Width = 1470
   GridDetail.Columns(COL.FROM_DOH_NO + 1).Width = 2500
   GridDetail.Columns(COL.USE_FLAG + 1).Width = 1680
   GridDetail.Columns(COL.USE_DOH_NO + 1).Width = 2500
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = False
   GridDetail.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub txtEngid_To_Change()
On Error GoTo ErrHandle

   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   ' chkToFile.Value = False
   'txtToFile.Text = ""
   'txtToFile.Locked = True
   ' Frame3.Enabled = False
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'Private Sub CheckFromTo()
'On Error GoTo ErrHandle
'
'   ENG_ID_FROM = ""
'   ENG_ID_TO = ""
'   ORG_ID_FROM = ""
'   ORG_ID_TO = ""
'
'   '******************ENG_ID***************'
'   If Len(Trim$(txtEngid_From.Text)) > 0 And Len(Trim$(txtEngid_To.Text)) > 0 Then
'      ENG_ID_FROM = Trim$(txtEngid_From.Text)
'      ENG_ID_TO = Trim$(txtEngid_To.Text)
'   End If
'   If Len(Trim$(txtEngid_From.Text)) > 0 And Len(Trim$(txtEngid_To.Text)) = 0 Then
'      ENG_ID_FROM = Trim$(txtEngid_From.Text)
'      ENG_ID_TO = Trim$(txtEngid_From.Text)
'   End If
'   If Len(Trim$(txtEngid_From.Text)) = 0 And Len(Trim$(txtEngid_To.Text)) > 0 Then
'      ENG_ID_FROM = Trim$(txtEngid_To.Text)
'      ENG_ID_TO = Trim$(txtEngid_To.Text)
'   End If
'
'   '******************ORG_ID***************'
'   If Len(Trim$(txtOrg_from.Text)) > 0 And Len(Trim$(txtOrg_to.Text)) > 0 Then
'      ORG_ID_FROM = Trim$(txtOrg_from.Text)
'      ORG_ID_TO = Trim$(txtOrg_to.Text)
'   End If
'   If Len(Trim$(txtOrg_from.Text)) > 0 And Len(Trim$(txtOrg_to.Text)) = 0 Then
'      ORG_ID_FROM = Trim$(txtOrg_from.Text)
'      ORG_ID_TO = Trim$(txtOrg_from.Text)
'   End If
'   If Len(Trim$(txtOrg_from.Text)) = 0 And Len(Trim$(txtOrg_to.Text)) > 0 Then
'      ORG_ID_FROM = Trim$(txtOrg_to.Text)
'      ORG_ID_TO = Trim$(txtOrg_to.Text)
'   End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "CheckFromTo")
'   Err.Raise gErrhandler.LastErrNo, "CheckFromTo", gErrhandler.LastErrMsg
'End Sub

Private Sub MycmdOrg_idClick(ByRef txt As control, ByRef txtName As control)
On Error GoTo ErrHandle
Dim frm As frmEMSS138
Dim sData As String

   Set frm = New frmEMSS138
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = "Y"
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      txt.Text = Format_Org(sData)
      txtName.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   txt.SetFocus
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdOrg_idClick")
   Err.Raise gErrhandler.LastErrNo, "MycmdOrg_idClick", gErrhandler.LastErrMsg
End Sub

Private Function LoadDataOrg(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim sData As String
Dim sDataOrg As String
Dim aData(1) As String
LoadDataOrg = False

   sDataOrg = Format_Org(txt.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT
   If Not AddEXtra_Var(gSaSc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetOrg", pSASD, CALL_SERVICE_TIMEOUT)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetOrg" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
    If Not SASDShow_Return_Get(gSaSc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT 'mNew_Org_id = "":

   'Output Data
'   mNew_Org_id = ""
'   mNew_Org_id = gSASc.SASDGetValue(rcode, "ORG_ID")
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

Private Function Validate_mskDohNo(ByVal MskEd As MaskEdBox) As Boolean
On Error GoTo ErrHandle
 Dim sFormat As String
 Dim intLenght As Integer
 
   Validate_mskDohNo = False
   
   If gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
      sFormat = gConstMachineFormat9
      intLenght = 9
   Else 'นอกเงินทุน
      sFormat = gConstMachineFormat8
      intLenght = 8
   End If
   
 

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_mskDohNo")
   Err.Raise gErrhandler.LastErrNo, "Validate_mskDohNo", gErrhandler.LastErrMsg
End Function


Private Function OpenSaveFile(Optional ByVal strFileName As String) As Boolean
On Error GoTo ErrHandle


Dim mfsoFile As FileSystemObject
Dim mstrFileName As String
Dim mfGet As file
Dim mtsmFile As TextStream

   OpenSaveFile = False
      
   Set mfsoFile = New FileSystemObject
   If mfsoFile.FileExists(strFileName) Then              ' If this File exists
      Set mfGet = mfsoFile.GetFile(strFileName)        ' Get the file's information
      If mfGet.Attributes And ReadOnly Then                 ' If this file is readonly
         If MsgBox(strFileName & " is Read Only. Would you like to continue?", vbYesNo) = vbNo Then
            GoTo BeforeExit
         End If
         mfGet.Attributes = mfGet.Attributes - ReadOnly
      Else
        ' If MsgBox(strFileName & " already exists. Do you want to replace it?", vbYesNo) = vbNo Then
         '   GoTo BeforeExit
         'End If
      End If
   Else
   End If
   Set mtsmFile = mfsoFile.CreateTextFile(strFileName, True, False)
   OpenSaveFile = True
   
BeforeExit:
   Set mfGet = Nothing
   Set mfsoFile = Nothing
   Exit Function
ErrHandle:
   MsgBox Err.Description & "(" & strFileName & ")", vbCritical
   Set mfsoFile = Nothing
   Set mtsmFile = Nothing
   Set mfGet = Nothing
   Exit Function

   Call gErrhandler.LogError(MODULE_NAME, "OpenSaveFile")
   Err.Raise gErrhandler.LastErrNo, "OpenSaveFile", gErrhandler.LastErrMsg
End Function

Private Sub txtEngine_cur_num_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
   ' chkToFile.Value = False
   'txtToFile.Text = ""
   'txtToFile.Locked = True
   ' Frame3.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngine_cur_num_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtEngine_num_Change()
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngine_num_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRunning_Num_Change()
On Error GoTo ErrHandle
   mArray.Clear
   mGridEX.Rebind
   cmdPrint.enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRunning_Num_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDohNo_Change(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   mDohId(index) = ""
   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskDohNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDohNo_GotFocus(index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(MskDohNo(index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDohNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskDohNo_KeyPress(index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Call GetDOH(MskDohNo(index), gCurrBudgetEquipType, mDohId(index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskDohNo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngineNum_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngineNum_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle
   txtMakeName.Text = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtMakeCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
   If mskDate(0).Text = gConstMskDate And mskDate(1).Text = gConstMskDate And _
      txtMakeName.Text = "" And txtModel.Text = "" And _
      txtEngineNum.Text = "" And cboNewFlag.listindex = -1 And cboUseFlag.listindex = -1 And _
      MskDohNo(CONS_DOH_OLD).Text = ClearMskEd(MskDohNo(CONS_DOH_OLD)) And MskDohNo(CONS_DOH_USE).Text = ClearMskEd(MskDohNo(CONS_DOH_USE)) Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, False, , "วันที่บันทึก", , False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , "ถึง", , False) Then
      mLock.UnlockUI
      mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, "วันที่บันทึก", "ถึง", False) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtMakeCode.Text <> "" And Not IsNumeric(txtMakeCode.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "ยี่ห้อเครื่องจักรกล"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub txtMakeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim modelName As String
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetENMake(Trim$(txtMakeCode.Text), "ยี่ห้อเครื่องจักรกล", modelName) Then GoTo BEFORE_EXIT
   txtMakeName.Text = modelName
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtModel_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtModel_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pData() As String
Dim pSASD As Long: Dim rcode As Long
Dim Rowcount As Long: Dim sData As String
Dim docDateFr As String: Dim docDateTo As String
Dim enMakeCode As String: Dim enModel As String
Dim engineNum As String: Dim i As Long
Dim newFlag As String: Dim useFlag As String
Dim DohNo As String
Dim cls As clsPipeData
LoadData = False
   pSASD = gSaSc.SASDAlloc

   mArray.Clear
   docDateFr = DateDMY2YMD(mskDate(0).Text)
   docDateTo = DateDMY2YMD(mskDate(1).Text)
   enMakeCode = Trim$(txtMakeCode.Text)
   enModel = Trim$(txtModel.Text)
   engineNum = Trim$(txtEngineNum.Text)
   
   If cboNewFlag.Text = ENGINE_STATUS_NEW_DESC Then
      newFlag = ENGINE_STATUS_NEW
   ElseIf cboNewFlag.Text = ENGINE_STATUS_OLD_DESC Then
      newFlag = ENGINE_STATUS_OLD
   Else
      newFlag = ""
   End If
   
   If cboUseFlag.Text = ENGINE_STATUS_USE_Y_DESC Then
      useFlag = ENGINE_STATUS_USE_Y
   ElseIf cboUseFlag.Text = ENGINE_STATUS_USE_N_DESC Then
      useFlag = ENGINE_STATUS_USE_N
   Else
      useFlag = ""
   End If
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_FROM", docDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE_TO", docDateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EN_MAKE_CODE", enMakeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EN_MODEL", enModel) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ENGINE_NUM", engineNum) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "NEW_FLAG", newFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", useFlag) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "FROM_DOH_ID", mDohId(CONS_DOH_OLD)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USE_DOH_ID", mDohId(CONS_DOH_USE)) Then GoTo BEFORE_EXIT


   If Not CallService(gSaSc, "E1_SrhEngineReserve", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Set cls = New clsPipeData

   Rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))
   If Not cls.init(gSaSc, ColumnPipe, Rowcount, COL.count, rcode) Then GoTo BEFORE_EXIT
   
   Call cls.SetValue(COL.EN_RESERVE_ID, "EN_RESERVE_ID")
   Call cls.SetValue(COL.DOC_DATE, "DOC_DATE")
   Call cls.SetValue(COL.EN_MAKE_NAME, "EN_MAKE_NAME")
   Call cls.SetValue(COL.EN_MODEL, "EN_MODEL")
   Call cls.SetValue(COL.ENGINE_NUM, "ENGINE_NUM")
   Call cls.SetValue(COL.NEW_FLAG, "NEW_FLAG")
   Call cls.SetValue(COL.USE_FLAG, "USE_FLAG")
   Call cls.SetValue(COL.USE_DOH_NO, "USE_DOH_NO")
   Call cls.SetValue(COL.FROM_DOH_NO, "FROM_DOH_NO")

   
   
   For i = 1 To Rowcount
      ReDim pData(0 To COL.count) As String
      pData(COL.seq) = i
      pData(COL.EN_RESERVE_ID) = cls.GetValue(COL.EN_RESERVE_ID)
      pData(COL.DOC_DATE) = ThaiDate(cls.GetValue(COL.DOC_DATE))
      pData(COL.EN_MODEL) = cls.GetValue(COL.EN_MODEL)
      pData(COL.EN_MAKE_NAME) = cls.GetValue(COL.EN_MAKE_NAME)
      pData(COL.ENGINE_NUM) = cls.GetValue(COL.ENGINE_NUM)
      pData(COL.NEW_FLAG) = cls.GetValue(COL.NEW_FLAG)
      pData(COL.USE_FLAG) = cls.GetValue(COL.USE_FLAG)
      DohNo = cls.GetValue(COL.USE_DOH_NO)
      If DohNo <> "" Then pData(COL.USE_DOH_NO) = Format_Machine(DohNo)
      DohNo = cls.GetValue(COL.FROM_DOH_NO)
      If DohNo <> "" Then pData(COL.FROM_DOH_NO) = Format_Machine(DohNo)

      mArray.Add pData
   Next i

cmdPrint.enabled = True
mGridEX.Rebind
 LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
