VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS431 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7245
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11820
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7245
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   1320
      TabIndex        =   20
      Top             =   6480
      Width           =   6735
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   210
         Width           =   1030
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   6240
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   180
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1200
         TabIndex        =   21
         Top             =   180
         Width           =   5010
         _ExtentX        =   8837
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
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   13
      Top             =   6600
      Width           =   1200
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1545
      Left            =   0
      TabIndex        =   16
      Top             =   0
      Width           =   11715
      Begin EMS.SmartTextBox txtTypeCode 
         Height          =   315
         Index           =   1
         Left            =   1920
         TabIndex        =   0
         Top             =   375
         Width           =   555
         _ExtentX        =   979
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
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
      Begin VB.CommandButton cmdDoh_id 
         Caption         =   "..."
         Height          =   315
         Left            =   3340
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   1095
         Width           =   375
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   10380
         TabIndex        =   11
         Top             =   735
         Width           =   1200
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   10380
         TabIndex        =   10
         Top             =   315
         Width           =   1200
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2505
         TabIndex        =   1
         Top             =   375
         Width           =   375
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   315
         Index           =   2
         Left            =   2505
         TabIndex        =   3
         Top             =   735
         Width           =   375
      End
      Begin EMS.SmartTextBox txtTypeCode 
         Height          =   315
         Index           =   2
         Left            =   1920
         TabIndex        =   2
         Top             =   735
         Width           =   555
         _ExtentX        =   979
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
      Begin EMS.SmartTextBox txtAssetNetFrom 
         Height          =   315
         Left            =   7140
         TabIndex        =   8
         Top             =   735
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         InputStyle      =   2
         MaxValue        =   9999999999999.99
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
      Begin EMS.SmartTextBox txtDeprecTo 
         Height          =   315
         Left            =   8835
         TabIndex        =   7
         Top             =   375
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         InputStyle      =   2
         MaxValue        =   9999999999999.99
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
      Begin EMS.SmartTextBox txtAssetNetTo 
         Height          =   315
         Left            =   8835
         TabIndex        =   9
         Top             =   735
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         InputStyle      =   2
         MaxValue        =   9999999999999.99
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
      Begin EMS.SmartTextBox txtDeprecFrom 
         Height          =   315
         Left            =   7140
         TabIndex        =   6
         Top             =   375
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         InputStyle      =   2
         MaxValue        =   9999999999999.99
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
      Begin MSMask.MaskEdBox mskDoh_id 
         Height          =   315
         Left            =   1920
         TabIndex        =   4
         Top             =   1095
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   14
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDescMachType 
         Height          =   315
         Index           =   1
         Left            =   2895
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   375
         Width           =   2670
         _ExtentX        =   4710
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
      Begin EMS.SmartTextBox txtDescMachType 
         Height          =   315
         Index           =   2
         Left            =   2895
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   735
         Width           =   2670
         _ExtentX        =   4710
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
      Begin VB.Label lblAsset 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "มูลค่าสินทรัพย์สุทธิ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5745
         TabIndex        =   26
         Top             =   795
         Width           =   1290
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8595
         TabIndex        =   25
         Top             =   795
         Width           =   180
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   8595
         TabIndex        =   24
         Top             =   435
         Width           =   180
      End
      Begin VB.Label lblDeprec 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ค่าเสื่อมสะสม"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6135
         TabIndex        =   23
         Top             =   435
         Width           =   900
      End
      Begin VB.Label lblDoh_ID 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   285
         TabIndex        =   22
         Top             =   1155
         Width           =   1560
      End
      Begin VB.Label lblEq 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสประเภทเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   90
         TabIndex        =   19
         Top             =   435
         Width           =   1755
      End
      Begin VB.Label lblEqTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1665
         TabIndex        =   17
         Top             =   795
         Width           =   180
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10500
      TabIndex        =   18
      Top             =   6600
      Width           =   1200
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8160
      Top             =   6615
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4900
      Left            =   0
      TabIndex        =   12
      Top             =   1560
      Width           =   11700
      _ExtentX        =   20638
      _ExtentY        =   8652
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
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS431.frx":0000
      FormatStyle(2)  =   "frmACCS431.frx":015C
      FormatStyle(3)  =   "frmACCS431.frx":020C
      FormatStyle(4)  =   "frmACCS431.frx":02C0
      FormatStyle(5)  =   "frmACCS431.frx":0398
      FormatStyle(6)  =   "frmACCS431.frx":0450
      FormatStyle(7)  =   "frmACCS431.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS431.frx":0550
   End
End
Attribute VB_Name = "frmACCS431"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS431"
Private Const SCREEN_ID = "ACCS431"
Private Const TITLE_NAME = "สืบค้นข้อมูลทะเบียนสินทรัพย์ กลุ่มเครื่องจักรกล"
Private CountAct As Long
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
Private iMode As Enum_ScrMode
Private Const mConstMachineFormat13 = "__-____-__-_"

Private rpt As clsReport

'GRID1
Private Enum COL
   C_NO
   C_DOH_NO
   C_ORG_NAME
   C_EQ_TYPE_NAME
   C_EQ_MAKE_NAME
   C_EQ_MODEL_NAME
   C_License_Num
   C_ECO_LIFE_DOH
   C_COST
   C_RECEIPT_DATE
   C_DEPREC_VALUE
   C_DEPREC_YEAR
   C_DEPREC_ACCR
   C_ASSET_NET_VALUE
   C_EQ_STATUS_NAME
   C_SEQ
   C_ORDER_NO
   C_COUNT
End Enum

Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Dim blnEOF As Boolean

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetEnable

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
   Call ClearGrid
   Call SetEnable
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDoh_id_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmEMSS128
Set frm = New frmEMSS128

   Load frm
   frm.show vbModal
   If Not frm.SelectCancel Then
   mskDoh_id.Text = frm.DOH_NO
   
   End If
   Unload frm

   
BEFORE_EXIT:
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

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectFile
   
   DoEvents
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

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

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName
   
   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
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

Private Sub cmdFind_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmEMSS814
Set frm = New frmEMSS814
   frm.gCase = gConstCaseTYPE_MACHINE
   frm.gSCREEN_ID = "EMSS814"
   frm.gTITLE_NAME = "ค้นหาประเภทเครื่องจักรกล"
   Load frm
   frm.show vbModal
   If frm.gConfirm Then
      txtTypeCode(Index).Text = frm.gEQ_TYPE_CODE
      txtDescMachType(Index).Text = frm.gEQ_TYPE_NAME
   End If
   

BEFORE_EXIT:
   Unload frm
   Set frm = Nothing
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   
   Dim mErrCode As Long
   Dim sCondition As String
   
   Dim cls As clsRptACCS431
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsRptACCS431
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.InitGrid = mCGridEx
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   
   sCondition = "เงื่อนไข: รหัสประเภทเครื่องจักรกล " & txtTypeCode(1).Text
   
   If txtTypeCode(1).Text <> txtTypeCode(2).Text And txtTypeCode(2).Text <> "" Then
      sCondition = sCondition & " ถึง " & txtTypeCode(2).Text
   Else
      sCondition = sCondition & " " & txtDescMachType(2).Text
   End If
   
   If mskDoh_id.Text <> gConstMachineFormat9 Then
      sCondition = sCondition & ", หมายเลขเครื่องจักรกล " & mskDoh_id.Text
   End If
   
   If txtDeprecFrom.Text <> "" Then
      sCondition = sCondition & ", ช่วงค่าเสื่อมสะสม " & txtDeprecFrom.Text & " ถึง " & txtDeprecTo.Text
   End If
   
   If txtAssetNetFrom.Text <> "" Then
      sCondition = sCondition & ", มูลค่าสินทรัพย์สุทธิ " & txtAssetNetFrom.Text & " ถึง " & txtAssetNetTo.Text
   End If
   
   cls.set_CONDITION = sCondition

   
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
   
   If Not validateData Then GoTo BEFORE_EXIT
   Call LoadData
   Call SetEnable
   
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
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID

   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call SetTabIndex
   Call SetEnable
  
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

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer

   Index = 0
   txtTypeCode(1).tabIndex = Index
   Index = Index + 1
   cmdFind(1).tabIndex = Index
   Index = Index + 1
   
   txtTypeCode(2).tabIndex = Index
   Index = Index + 1
   cmdFind(2).tabIndex = Index
   Index = Index + 1
   
   mskDoh_id.tabIndex = Index
   Index = Index + 1
   cmdDoh_id.tabIndex = Index
   Index = Index + 1
   
   txtDeprecFrom.tabIndex = Index
   Index = Index + 1
   txtDeprecTo.tabIndex = Index
   Index = Index + 1
   
   txtAssetNetFrom.tabIndex = Index
   Index = Index + 1
   txtAssetNetTo.tabIndex = Index
   Index = Index + 1
         
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdClear.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdPrint.tabIndex = Index
   Index = Index + 1
   chkToFile.tabIndex = Index
   Index = Index + 1
   cmdToFile.tabIndex = Index
   Index = Index + 1
   
   cmdExit.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnable()
On Error GoTo ErrHandle

   If grdData.RowCount <= 0 Then
      grdData.Enabled = False
      cmdPrint.Enabled = False
      chkToFile.value = Unchecked
      chkToFile.Enabled = False
   Else
      grdData.Enabled = True
      cmdPrint.Enabled = True
      chkToFile.Enabled = True
   End If
   
   If chkToFile.value = checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnable")
   Err.Raise gErrhandler.LastErrNo, "SetEnable", gErrhandler.LastErrMsg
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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขรหัสกรม", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทเครื่องจักรกล", 17, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อเครื่องจักรกล", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่นเครื่องจักรกล", 12, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขทะเบียน", 13, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อ", 10, jgexAlignRight)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มคิดค่าเสื่อมราคา", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเสื่อมประจำเดือน", 15, jgexAlignRight)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเสื่อมประจำปี", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเสื่อมสะสม", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มูลค่าสินทรัพย์สุทธิ", 15, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 10, jgexAlignCenter)
   
   m_TotalWidth = 100
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

mCGridEx.ColumnFormat(COL.C_COUNT) = cfNone
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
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
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i, j As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
   LoadData = False
   mCArray.Clear
   mCGridEx.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_EQ_TYPE_CODE", Trim$(txtTypeCode(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_EQ_TYPE_CODE", Trim$(txtTypeCode(2).Text)) Then GoTo BEFORE_EXIT
   
   If Replace(Replace(Trim$(mskDoh_id.Text), "_", ""), "-", "") <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", Replace(Replace(Trim$(mskDoh_id.Text), "_", ""), "-", "")) Then GoTo BEFORE_EXIT
   End If
   
   If txtDeprecFrom.Text <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_DEPREC_ACCR", UnFormat_Number(txtDeprecFrom.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If txtDeprecTo.Text <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_DEPREC_ACCR", UnFormat_Number(txtDeprecTo.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If txtAssetNetFrom.Text <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "FROM_ASSET_NET_VALUE", UnFormat_Number(txtAssetNetFrom.Text)) Then GoTo BEFORE_EXIT
   End If
   
   If txtAssetNetTo.Text <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TO_ASSET_NET_VALUE", UnFormat_Number(txtAssetNetTo.Text)) Then GoTo BEFORE_EXIT
   End If
   If Not modUtil.CallService(gSaSc, "A4_SrhRegEq", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
     
   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)
   

   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_DOH_NO, "DOH_NO")
   Call cls.SetValue(COL.C_EQ_TYPE_NAME, "EQ_TYPE_NAME")
   Call cls.SetValue(COL.C_EQ_MAKE_NAME, "EQ_MAKE_NAME")
   Call cls.SetValue(COL.C_EQ_MODEL_NAME, "EQ_MODEL_NAME")
   Call cls.SetValue(COL.C_License_Num, "LICENSE_NUM")
   Call cls.SetValue(COL.C_ECO_LIFE_DOH, "ECO_LIFE_DOH")
   Call cls.SetValue(COL.C_COST, "COST")
   Call cls.SetValue(COL.C_RECEIPT_DATE, "RECEIPT_DATE")
   Call cls.SetValue(COL.C_DEPREC_VALUE, "DEPREC_VALUE")
   Call cls.SetValue(COL.C_DEPREC_ACCR, "DEPREC_ACCR")
   Call cls.SetValue(COL.C_ASSET_NET_VALUE, "ASSET_NET_VALUE")
   Call cls.SetValue(COL.C_EQ_STATUS_NAME, "EQ_STATUS_NAME")
   Call cls.SetValue(COL.C_SEQ, "SEQ")
   Call cls.SetValue(COL.C_ORDER_NO, "ORDER_NO")
   Call cls.SetValue(COL.C_DEPREC_YEAR, "YEAR_DEPREC_VALUE")
   
   Dim eqDeprecCount As Integer
   
   ReDim pData(COL.C_COUNT) As String
   For i = 0 To RowCount - 1
      pData(COL.C_SEQ) = cls.GetValue(COL.C_SEQ)
      pData(COL.C_ORDER_NO) = cls.GetValue(COL.C_ORDER_NO)
      pData(COL.C_EQ_TYPE_NAME) = cls.GetValue(COL.C_EQ_TYPE_NAME)
      
      If pData(COL.C_SEQ) = 1 Then
         eqDeprecCount = eqDeprecCount + 1
         pData(COL.C_DOH_NO) = Format_Machine(cls.GetValue(COL.C_DOH_NO))
         pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
         pData(COL.C_NO) = eqDeprecCount
      Else
         pData(COL.C_DOH_NO) = ""
         pData(COL.C_ORG_NAME) = ""
         pData(COL.C_NO) = ""
      End If

      pData(COL.C_EQ_MAKE_NAME) = cls.GetValue(COL.C_EQ_MAKE_NAME)
      pData(COL.C_EQ_MODEL_NAME) = cls.GetValue(COL.C_EQ_MODEL_NAME)
      pData(COL.C_License_Num) = cls.GetValue(COL.C_License_Num)
      pData(COL.C_ECO_LIFE_DOH) = cls.GetValue(COL.C_ECO_LIFE_DOH)
      pData(COL.C_COST) = Format_Number(cls.GetValue(COL.C_COST))
      pData(COL.C_RECEIPT_DATE) = ThaiDate(cls.GetValue(COL.C_RECEIPT_DATE))
      pData(COL.C_DEPREC_VALUE) = Format_Number(cls.GetValue(COL.C_DEPREC_VALUE))
      pData(COL.C_DEPREC_YEAR) = Format_Number(cls.GetValue(COL.C_DEPREC_YEAR))
      pData(COL.C_DEPREC_ACCR) = Format_Number(cls.GetValue(COL.C_DEPREC_ACCR))
      pData(COL.C_ASSET_NET_VALUE) = Format_Number(cls.GetValue(COL.C_ASSET_NET_VALUE))
      pData(COL.C_EQ_STATUS_NAME) = cls.GetValue(COL.C_EQ_STATUS_NAME)

      mCArray.Add pData
   Next i
   
   Dim orderNo As Integer
   Dim maxOrder As Boolean
   
   For i = 1 To mCArray.ItemCount
        maxOrder = False
        If mCArray(i, COL.C_SEQ) <> "1" Then
            orderNo = val(mCArray(i, COL.C_ORDER_NO))
            If mCArray(i + 1, COL.C_SEQ) <> "2" And orderNo > 1 Then
                maxOrder = True
            End If
            If maxOrder Then
                For j = 0 To orderNo - 1
                    mCArray(i - j, COL.C_EQ_TYPE_NAME) = _
                    mCArray(i - j, COL.C_EQ_TYPE_NAME) & _
                    " ครั้งที่ " & orderNo - j
                Next j
            End If
        End If
   Next i

   mCGridEx.Rebind
   LoadData = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Function
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


Private Function LoadTypeMachine(ByVal Index As Integer) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
LoadTypeMachine = False


pSASD = gSaSc.SASDAlloc
If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", txtTypeCode(Index).Text) Then GoTo BEFORE_EXIT
If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSaSc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   LoadTypeMachine = True
   Call GetResMsg(0, GetMsg(No_Data_Found), lblEq.Caption, vbInformation, MSG_TITLE_INFORMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSaSc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, lblEq.Caption, sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

   txtDescMachType(Index).Text = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")


mCGridEx.Rebind
LoadTypeMachine = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadTypeMachine")
   Err.Raise gErrhandler.LastErrNo, "LoadTypeMachine", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmACCS431 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDoh_id_Change()
On Error GoTo ErrHandle
   Call ClearGrid
   Call SetEnable
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDoh_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDoh_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetNetFrom_Change()
On Error GoTo ErrHandle
   Call ClearGrid
   Call SetEnable
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetNetFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtAssetNetTo_Change()
On Error GoTo ErrHandle
   Call ClearGrid
   Call SetEnable
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtAssetNetTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDeprecFrom_Change()
On Error GoTo ErrHandle
   Call ClearGrid
   Call SetEnable
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDeprecFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDeprecTo_Change()
On Error GoTo ErrHandle
   Call ClearGrid
   Call SetEnable
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDeprecTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCode_Change(Index As Integer)
On Error GoTo ErrHandle
   txtDescMachType(Index).Text = ""
   Call ClearGrid
   Call SetEnable
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function validateData() As Boolean
On Error GoTo ErrHandle
   validateData = False
   
   If Len(txtTypeCode(1).Text) < 2 And Len(txtTypeCode(1).Text) > 0 Then
      Call GetResMsg(0, lblEq.Caption & "(จาก) ต้องมีจำนวน 2 ตัวอักษร", , vbExclamation, MSG_TITLE_INFORMATION)
      txtTypeCode(1).Text = ""
      mLock.UnlockUI
      If txtTypeCode(1).Enabled And txtTypeCode(1).Visible Then txtTypeCode(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtTypeCode(2).Text = "" And txtTypeCode(1).Text <> "" Then
      txtTypeCode(2).Text = txtTypeCode(1).Text
   End If
   
   If Len(txtTypeCode(2).Text) < 2 And Len(txtTypeCode(2).Text) > 0 Then
      Call GetResMsg(0, lblEq.Caption & " (ถึง) ต้องมีจำนวน 2 ตัวอักษร", , vbExclamation, MSG_TITLE_INFORMATION)
      txtTypeCode(2).Text = ""
      mLock.UnlockUI
      If txtTypeCode(2).Enabled And txtTypeCode(2).Visible Then txtTypeCode(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtTypeCode(1).Text <> "" And txtDescMachType(1).Text = "" Then
      If Not LoadTypeMachine(1) Then
         mLock.UnlockUI
         If txtTypeCode(1).Enabled And txtTypeCode(1).Visible Then txtTypeCode(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If txtTypeCode(2).Text <> "" And txtDescMachType(2).Text = "" Then
      If Not LoadTypeMachine(2) Then
         mLock.UnlockUI
         If txtTypeCode(2).Enabled And txtTypeCode(2).Visible Then txtTypeCode(2).SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(txtTypeCode(1).Text) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEq.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtTypeCode(1).Enabled And txtTypeCode(1).Visible Then txtTypeCode(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mskDoh_id.Text = mConstMachineFormat13 And UnFormat_Number(txtDeprecFrom.Text) = UnFormat_Number(0) And UnFormat_Number(txtDeprecTo.Text) = UnFormat_Number(0) And UnFormat_Number(txtAssetNetFrom.Text) = UnFormat_Number(0) And UnFormat_Number(txtAssetNetTo.Text) = UnFormat_Number(0) Then
      Call GetResMsg(0, GetMsg(Missing_Data, "นอกเหนือจาก" & lblEq.Caption & "อีกอย่างน้อย 1 เงื่อนไข"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDoh_id.Enabled And mskDoh_id.Visible Then mskDoh_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Not AccValidate_Number_FromTo(txtTypeCode(1).Text, txtTypeCode(2).Text, lblEq.Caption & "(จาก)", lblEq.Caption & "(ถึง)", False, False) Then
      mLock.UnlockUI
      If txtTypeCode(1).Enabled And txtTypeCode(1).Visible Then txtTypeCode(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If UnFormat_Number(txtDeprecFrom.Text) = UnFormat_Number(0) And UnFormat_Number(txtDeprecTo.Text) <> UnFormat_Number(0) Then
      txtDeprecFrom.Text = UnFormat_Number(0)
   End If
   
   If UnFormat_Number(txtDeprecFrom.Text) <> UnFormat_Number(0) And UnFormat_Number(txtDeprecTo.Text) = UnFormat_Number(0) Then
      txtDeprecTo.Text = txtDeprecFrom.Text
   End If
   
   If Not AccValidate_Number_FromTo(UnFormat_Number(txtDeprecFrom.Text), UnFormat_Number(txtDeprecTo.Text), lblDeprec.Caption & "(จาก)", lblDeprec.Caption & "(ถึง)", False, False) Then
      mLock.UnlockUI
      If txtDeprecFrom.Enabled And txtDeprecFrom.Visible Then txtDeprecFrom.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If UnFormat_Number(txtAssetNetFrom.Text) = UnFormat_Number(0) And UnFormat_Number(txtAssetNetTo.Text) <> UnFormat_Number(0) Then
      txtAssetNetFrom.Text = UnFormat_Number(0)
   End If
   
   If UnFormat_Number(txtAssetNetFrom.Text) <> UnFormat_Number(0) And UnFormat_Number(txtAssetNetTo.Text) = UnFormat_Number(0) Then
      txtAssetNetTo.Text = txtAssetNetFrom.Text
   End If
   
   If Not AccValidate_Number_FromTo(UnFormat_Number(txtAssetNetFrom.Text), UnFormat_Number(txtAssetNetTo.Text), lblAsset.Caption & "(จาก)", lblAsset.Caption & "(ถึง)", False, False) Then
      mLock.UnlockUI
      If txtAssetNetFrom.Enabled And txtAssetNetFrom.Visible Then txtAssetNetFrom.SetFocus
      GoTo BEFORE_EXIT
   End If

   validateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   
   For Each obj In Me
      
      If TypeOf obj Is SmartTextBox Then
         If obj.name <> "txtOrgName" And gUser.Org_Center = "Y" Then obj.Text = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         If obj.name <> "mskorg" And gUser.Org_Center = "Y" Then obj.Text = ClearMskEd(obj)
      End If
   Next
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyAscii <> "13" Then GoTo BEFORE_EXIT
   If Len(txtTypeCode(Index).Text) = 0 Then
      Call GetResMsg(0, "กรุณากรอกข้อมูลรหัสประเภทเครื่องจักรกล", , vbExclamation, MSG_TITLE_INFORMATION)
      txtTypeCode(Index).Text = ""
      GoTo BEFORE_EXIT
   End If
   If Len(txtTypeCode(Index).Text) < 2 Then
      Call GetResMsg(0, "รหัสประเภทเครื่องจักรกลต้องมีจำนวน 2 ตัวอักษร", , vbExclamation, MSG_TITLE_INFORMATION)
      txtTypeCode(Index).Text = ""
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadTypeMachine(Index) Then
      txtTypeCode(Index).Text = ""
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


