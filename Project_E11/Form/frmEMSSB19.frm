VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSSB19 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7485
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11880
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7485
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   0
      TabIndex        =   19
      Top             =   -60
      Width           =   11745
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1500
         Left            =   120
         TabIndex        =   26
         Top             =   150
         Width           =   11490
         Begin EMS.SmartTextBox txtSupplierCode 
            Height          =   315
            Left            =   4500
            TabIndex        =   32
            Top             =   660
            Width           =   645
            _ExtentX        =   1138
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtF109 
            Height          =   315
            Left            =   1440
            TabIndex        =   0
            Top             =   280
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   7950
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   280
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   5580
            Style           =   1  'Graphical
            TabIndex        =   2
            Top             =   280
            Width           =   375
         End
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   21
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   20
            Top             =   0
            Width           =   0
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9660
            TabIndex        =   13
            Top             =   630
            Width           =   1395
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9690
            TabIndex        =   11
            Top             =   150
            Width           =   1395
         End
         Begin VB.CommandButton cmdSupplier 
            Caption         =   "..."
            Height          =   315
            Left            =   5190
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   660
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   2520
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   1035
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   3
            Left            =   5600
            Style           =   1  'Graphical
            TabIndex        =   10
            Top             =   1035
            Width           =   375
         End
         Begin EMS.SmartTextBox txtSupplierName 
            Height          =   315
            Left            =   5600
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   660
            Width           =   3750
            _ExtentX        =   6615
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
            Height          =   300
            Index           =   2
            Left            =   1440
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   3
            Left            =   4500
            TabIndex        =   9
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   4500
            TabIndex        =   1
            Top             =   280
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   6870
            TabIndex        =   3
            Top             =   280
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtF101 
            Height          =   315
            Left            =   1440
            TabIndex        =   5
            Top             =   660
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin VB.Label lblF109 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สัญญาเลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   570
            TabIndex        =   31
            Top             =   333
            Width           =   795
         End
         Begin VB.Label lblF101 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "พ.1-01 เลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   510
            TabIndex        =   30
            Top             =   720
            Width           =   855
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   6600
            TabIndex        =   29
            Top             =   333
            Width           =   180
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สัญญา"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   3645
            TabIndex        =   28
            Top             =   333
            Width           =   750
         End
         Begin VB.Label lblSupplier 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFF0E1&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้จำหน่าย"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   3720
            TabIndex        =   25
            Top             =   720
            Width           =   675
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เริ่มต้นสัญญา"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   120
            TabIndex        =   24
            Top             =   1088
            Width           =   1245
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สิ้นสุดสัญญา"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   3
            Left            =   3240
            TabIndex        =   23
            Top             =   1088
            Width           =   1155
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4695
         Left            =   120
         TabIndex        =   12
         Top             =   1710
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   8281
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
         FormatStyle(1)  =   "frmEMSSB19.frx":0000
         FormatStyle(2)  =   "frmEMSSB19.frx":015C
         FormatStyle(3)  =   "frmEMSSB19.frx":020C
         FormatStyle(4)  =   "frmEMSSB19.frx":02C0
         FormatStyle(5)  =   "frmEMSSB19.frx":0398
         FormatStyle(6)  =   "frmEMSSB19.frx":0450
         FormatStyle(7)  =   "frmEMSSB19.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB19.frx":0550
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10245
      TabIndex        =   18
      Top             =   6600
      Width           =   1395
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   120
      TabIndex        =   14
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
      Width           =   7145
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H80000005&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   15
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   6620
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1270
         TabIndex        =   16
         Top             =   180
         Width           =   5305
         _ExtentX        =   9366
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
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
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8810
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
Attribute VB_Name = "frmEMSSB19"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private mLock As clsLockUI
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mClsReport As clsReport
Dim clsPrt As clsPrintGrid

Private Const FilterPic = "CSV(*.csv)|*.csv|Text (*.txt)|*.txt"
Private mErrCode As Long

Private Const MODULE_NAME = "frmEMSSB19"
Private Const TITLE_NAME = "สืบค้นข้อมูลสัญญา"
Private Const SCREEN_ID = "EMSSB19"
Private mSCREEN_NO As String
Private partTypeDesc As String


Private Enum COL
   C_F109_NO = 0
   C_F109_DATE
   C_F101_NO
   C_F101_DATE
   C_SUPPLIER_NAME
   C_START_DATE
   C_END_DATE
   C_TOT_AMT_NOVAT
   C_VAT_AMT
   C_TOT_AMOUNT
   C_DETAIL
   C_STATUS
   C_COUNT
End Enum


Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & mSCREEN_NO & ".csv"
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

   Call ClearCondition
   Call ClearGrid
   
   If txtF109.Visible And txtF109.Enabled Then
      txtF109.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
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
   Set frmEMSSB19 = Nothing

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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   
   Dim sCondition As String
   Dim sConditionFix As String
   
   Load frmPreview

   Set clsPrt.VSPrinter = frmPreview.mSVSP
   Set clsPrt.initGrid = mGridEX
   clsPrt.set_SCREEN_ID = mSCREEN_NO
   clsPrt.set_TITLE_NAME = TITLE_NAME & partTypeDesc
   clsPrt.SET_ORIENTATION = orLandscape
   
   clsPrt.ColumnFormat = "15|8|12|8|10|8|8|10|10|10|15|8"
   clsPrt.ColumnAdjust = "0.9|0|0.9|0|0.9|0|0|0|0|0|0.9|0.9"

   sConditionFix = "เงื่อนไข: "

   If txtF109.Text <> "" Then sCondition = sCondition & sConditionFix & "สัญญาเลขที่: " & txtF109.Text

   If mskDate(0).Text <> gConstMskDate Then
      If sCondition = "" Then
        sCondition = sCondition & sConditionFix
      Else
        sCondition = sCondition & ", "
     End If
        sCondition = sCondition & "วันที่สัญญา: " & mskDate(0).Text
        If mskDate(0).Text <> mskDate(1).Text Then
           sCondition = sCondition & " ถึง " & mskDate(1).Text
        End If
   End If

   If txtF101.Text <> "" Then
        If sCondition = "" Then
            sCondition = sCondition & sConditionFix
       Else
            sCondition = sCondition & ",  "
      End If
    
      sCondition = sCondition & "อ้างอิง พ. 1-01 เลขที่: " & txtF101.Text
   End If

   If txtSupplierCode.id <> "" Then
        If sCondition = "" Then
            sCondition = sCondition & sConditionFix & "ผู้จำหน่าย: " & txtSupplierCode.Text & " " & txtSupplierName.Text
       Else
            sCondition = sCondition & ", ผู้จำหน่าย: " & txtSupplierCode.Text & " " & txtSupplierName.Text
      End If
   End If

   If mskDate(2).Text <> gConstMskDate Then
      If sCondition = "" Then
        sCondition = sCondition & sConditionFix
      Else
        sCondition = sCondition & ", "
     End If
        sCondition = sCondition & "วันที่เริ่มต้นสัญญา: " & mskDate(2).Text
        If mskDate(2).Text <> mskDate(3).Text Then
           sCondition = sCondition & " ถึง " & mskDate(3).Text
        End If
   End If
   
   If sCondition = "" Then sCondition = sCondition & sConditionFix
   clsPrt.set_CONDITION = sCondition
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not clsPrt.Previews(mErrCode) Then GoTo BEFORE_EXIT
    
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
   
   If Not Validate Then
        mLock.UnlockUI
        GoTo BEFORE_EXIT
   End If
   
    If Not LoadData Then
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   mLock.UnlockUI
   cmdPrint.Enabled = True
   Frame3.Enabled = True
   chkToFile.Enabled = True
   
   If grdData.Visible And grdData.Enabled Then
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

Private Sub cmdSupplier_Click()
On Error GoTo ErrHandle
Dim frm As frmACCL005
   If Not mLock.LockUI Then
      Exit Sub
   End If

     Call OnCmdSupplierClick(gUser.org_id, txtSupplierCode, txtSupplierName)

BEFORE_EXIT:
   Set frm = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSupplier_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = TITLE_NAME & partTypeDesc
   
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

   Dim i As Integer
   
   
   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO
   
   Select Case gCurrAppPartType
   
      Case gAppType.App_Part_Type_P
         partTypeDesc = "การจัดซื้อครุภัณฑ์สำนักงาน"
      Case gAppType.App_Part_Type_E
         partTypeDesc = "การจัดซื้อเครื่องจักรกล"
      Case gAppType.App_Part_Type_S
         partTypeDesc = "จ้าง"
      Case Else
      
   End Select
 
   Call initGrid
   Call SetProperty
   Call SetTabIndex
   
   Call InitForm_Style(Me, True, True, True)
   
   Me.Caption = TITLE_NAME & partTypeDesc & Space(1) & "[" & mSCREEN_NO & "]"
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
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
Private Sub initGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mGridEX = New CGridEX
  Set mArray = New CgrdArray
  Set clsPrt = New clsPrintGrid



   Call Grid_Init_Default(grdData, True, True, True)
   
   Dim strColSupplerName As String
   
   Select Case gCurrAppPartType
   
      Case gAppType.App_Part_Type_S
         strColSupplerName = "ผู้รับจ้าง"
      Case Else
         strColSupplerName = "ผู้จำหน่าย"
   End Select
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สัญญาเลขที่", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิง พ.1-0 เลขที่", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, strColSupplerName, 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เริ่มต้นสัญญา", 8, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สิ้นสุดสัญญา", 8, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาไม่รวมภาษีมูลค่าเพิ่ม", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ภาษีมูลค่าเพิ่ม", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคารวมทั้งสิ้น", 10, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 10, jgexAlignLeft)

   m_TotalWidth = 58

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mArray.init(COL.C_COUNT)
   Call mGridEX.InitObject(grdData, mArray, , True)


   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function Validate() As Boolean
On Error GoTo ErrHandle
   Dim eERR As Enum_ErrorType
   Validate = False
   
     '==== วันที่สัญญา ===='
    
    If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่สัญญา (จาก)", "วันที่สัญญา (ถึง)", False, False, False, eERR) Then
         mLock.UnlockUI
       If eERR = ERR_TYPE_FROM Then
          If mskDate(0).Visible And mskDate(0).Enabled Then
             mskDate(0).SetFocus
             
          End If
       Else
          If mskDate(1).Visible And mskDate(1).Enabled Then
             mskDate(1).SetFocus
          End If
       End If
       GoTo BEFORE_EXIT
    End If
    
    '==== วันที่เริ่มต้นสัญญา ===='
    
    If Not AccValidate_Date_FromTo_Ex(mskDate(2), mskDate(3), "วันที่เริ่มต้นสัญญา", "วันที่สิ้นสุดสัญญา", False, False, False, eERR) Then
         mLock.UnlockUI
       If eERR = ERR_TYPE_FROM Then
          If mskDate(2).Visible And mskDate(2).Enabled Then
             mskDate(2).SetFocus
          End If
       Else
          If mskDate(3).Visible And mskDate(3).Enabled Then
             mskDate(3).SetFocus
          End If
       End If
       GoTo BEFORE_EXIT
    End If
    
    '==== ผู้จำหน่าย ===='
    

    If txtSupplierCode.Text <> "" Then
        If Len(txtSupplierCode.id) = 0 Then
            If Not AccValidate_Lengh(txtSupplierCode.Text, "ผู้จำหน่าย", 4, 4, False) Then
               mLock.UnlockUI
                If txtSupplierCode.Enabled And txtSupplierCode.Visible Then
                   txtSupplierCode.SetFocus
                End If
                GoTo BEFORE_EXIT
             End If

         If Not GetSupplier(gUser.org_id, txtSupplierCode, txtSupplierName) Then
            eERR = Enum_ErrorType.ERR_TYPE_FROM
            GoTo BEFORE_EXIT
         End If
      End If
   End If


   
   Validate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim pdata(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   
   Dim sF109No As String
   Dim sF109DateFr As String
   Dim sF109DateTo As String
   Dim sF101No As String
   Dim sStartDate As String
   Dim sEndDate As String
   Dim sSupplierId As String
   
   
   LoadData = False
   
   
   sF109No = txtF109.Text
   sF109DateFr = DateDMY2YMD(mskDate(0).Text)
   sF109DateTo = DateDMY2YMD(mskDate(1).Text)
   sF101No = txtF101.Text
   sSupplierId = txtSupplierCode.id
   sStartDate = DateDMY2YMD(mskDate(2).Text)
   sEndDate = DateDMY2YMD(mskDate(3).Text)
   
   
   mArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "F109_NO", sF109No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F109_DATE_FR", sF109DateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F109_DATE_TO", sF109DateTo) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "F101_NO", sF101No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "START_DATE", sStartDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "END_DATE", sEndDate) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SUPPLIER_ID", sSupplierId) Then GoTo BEFORE_EXIT
   
   
   If Not modUtil.CallService(gSaSc, "E11_SrhF109", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = gSaSc.SASDGetValue(rcode, "RECORD_COUNT")

   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
      Call cls.SetValue(COL.C_F109_NO, "F109_NO")
      Call cls.SetValue(COL.C_F109_DATE, "F109_DATE")
      Call cls.SetValue(COL.C_F101_NO, "F101_NO")
      Call cls.SetValue(COL.C_F101_DATE, "F101_DATE")
      Call cls.SetValue(COL.C_SUPPLIER_NAME, "SUPPLIER_NAME")
      Call cls.SetValue(COL.C_START_DATE, "START_DATE")
      Call cls.SetValue(COL.C_END_DATE, "END_DATE")
      Call cls.SetValue(COL.C_TOT_AMT_NOVAT, "TOT_AMT_NOVAT")
      Call cls.SetValue(COL.C_VAT_AMT, "VAT_AMT")
      Call cls.SetValue(COL.C_TOT_AMOUNT, "TOT_AMOUNT")
      Call cls.SetValue(COL.C_DETAIL, "DETAIL")
      Call cls.SetValue(COL.C_STATUS, "STATUS")

   For i = 0 To rowCount - 1
      pdata(COL.C_F109_NO) = cls.GetValue(COL.C_F109_NO)
      pdata(COL.C_F109_DATE) = ThaiDate(cls.GetValue(COL.C_F109_DATE))
      pdata(COL.C_F101_NO) = cls.GetValue(COL.C_F101_NO)
      pdata(COL.C_F101_DATE) = ThaiDate(cls.GetValue(COL.C_F101_DATE))
      pdata(COL.C_SUPPLIER_NAME) = cls.GetValue(COL.C_SUPPLIER_NAME)
      pdata(COL.C_START_DATE) = ThaiDate(cls.GetValue(COL.C_START_DATE))
      pdata(COL.C_END_DATE) = ThaiDate(cls.GetValue(COL.C_END_DATE))
      pdata(COL.C_TOT_AMT_NOVAT) = Format_Money(cls.GetValue(COL.C_TOT_AMT_NOVAT))
      pdata(COL.C_VAT_AMT) = Format_Money(cls.GetValue(COL.C_VAT_AMT))
      pdata(COL.C_TOT_AMOUNT) = Format_Money(cls.GetValue(COL.C_TOT_AMOUNT))
      pdata(COL.C_DETAIL) = cls.GetValue(COL.C_DETAIL)
      pdata(COL.C_STATUS) = cls.GetValue(COL.C_STATUS)

      mArray.Add (pdata)
   Next i
  
   LoadData = True

BEFORE_EXIT:
   mGridEX.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub mskDate_Change(Index As Integer)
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

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF101_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF109_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF109_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub ClearGrid()
On Error GoTo ErrHandle

   If grdData.rowCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
   End If

   cmdPrint.Enabled = False
   chkToFile.value = vbUnchecked
   txtToFile.Text = ""
   chkToFile.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub
Private Sub ClearCondition()
On Error GoTo ErrHandle
   Dim i As Integer
   
   txtF101.Text = ""
   txtF101.SetFocus
   
   txtF109.Text = ""
   txtF109.SetFocus
   
   For i = 0 To mskDate.count - 1
      mskDate(i).Text = gConstMskDate
   Next i
   
   txtSupplierCode.Text = ""
   txtSupplierCode.id = ""
   txtSupplierName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub


Private Sub txtSupplierCode_Change()

On Error GoTo ErrHandle
   txtSupplierName.Text = ""
   txtSupplierCode.id = ""
   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSupplierCode_KeyPress(KeyAscii As Integer)

On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then GoTo BEFORE_EXIT
   
   If Not AccValidate_Lengh(txtSupplierCode.Text, lblSupplier.Caption, 4, 4, False, True) Then
      mLock.UnlockUI
      If txtSupplierCode.Enabled And txtSupplierCode.Visible Then
         txtSupplierCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

    If Not GetSupplier(gUser.org_id, txtSupplierCode, txtSupplierName) Then GoTo BEFORE_EXIT
    
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSupplierCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub SetProperty()
On Error GoTo ErrHandle

   Dim i As Integer
   txtF101.Enabled = True
   txtF101.TabStop = True
   txtF101.alignMent = vbLeftJustify
   txtF101.maxLength = 20
   
   txtF109.Enabled = True
   txtF109.TabStop = True
   txtF109.alignMent = vbLeftJustify
   txtF109.maxLength = 40
   
   
   For i = 0 To mskDate.count - 1
        mskDate(i).Mask = gConstMskDateFormat
        mskDate(i).Enabled = True
        mskDate(i).TabStop = True
        cmdDate(i).TabStop = True
   Next i
  
      
   txtSupplierCode.Enabled = True
   txtSupplierCode.TabStop = True
   txtSupplierCode.alignMent = vbCenter
   txtSupplierCode.inputStyle = eNormal
   txtSupplierCode.maxLength = 4
   txtSupplierCode.MaxValue = 0

   
   cmdSearch.TabStop = True
   cmdClear.TabStop = True
   grdData.TabStop = True
   cmdPrint.TabStop = True
   chkToFile.TabStop = True
   txtToFile.TabStop = False
   cmdToFile.TabStop = True
   cmdExit.TabStop = True
   
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      lblSupplier.Caption = "ผู้รับจ้าง"
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   Err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtF109.tabIndex = Index
   Index = Index + 1
   
   mskDate(0).tabIndex = Index
   Index = Index + 1
   cmdDate(0).tabIndex = Index
   Index = Index + 1
   mskDate(1).tabIndex = Index
   Index = Index + 1
   cmdDate(1).tabIndex = Index
   Index = Index + 1
   
   txtF101.tabIndex = Index
   Index = Index + 1
   txtSupplierCode.tabIndex = Index
   Index = Index + 1
   cmdSupplier.tabIndex = Index
   Index = Index + 1
   mskDate(2).tabIndex = Index
   Index = Index + 1
   cmdDate(2).tabIndex = Index
   Index = Index + 1
   mskDate(3).tabIndex = Index
   Index = Index + 1
   cmdDate(3).tabIndex = Index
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
   txtToFile.tabIndex = Index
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

