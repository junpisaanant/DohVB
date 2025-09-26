VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS432 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7170
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11805
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7170
   ScaleWidth      =   11805
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   615
      Left            =   1350
      TabIndex        =   25
      Top             =   6470
      Width           =   6735
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   255
         Left            =   90
         TabIndex        =   21
         Top             =   240
         Width           =   1030
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   6240
         TabIndex        =   23
         Top             =   180
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1200
         TabIndex        =   22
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
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10515
      TabIndex        =   24
      Top             =   6590
      Width           =   1200
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   30
      TabIndex        =   20
      Top             =   6590
      Width           =   1200
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1600
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.CommandButton cmdPartCode 
         Caption         =   "..."
         Height          =   315
         Left            =   7800
         TabIndex        =   35
         Top             =   1095
         Width           =   375
      End
      Begin VB.CommandButton cmdFindPTypeCode 
         Caption         =   "..."
         Height          =   315
         Left            =   2145
         TabIndex        =   8
         Top             =   1095
         Width           =   375
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2145
         TabIndex        =   5
         Top             =   735
         Width           =   375
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2145
         TabIndex        =   2
         Top             =   375
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   0
         Left            =   7410
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   375
         Width           =   375
      End
      Begin VB.CommandButton cmdCalen 
         Height          =   315
         Index           =   1
         Left            =   9330
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   375
         Width           =   375
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   375
         Left            =   10320
         TabIndex        =   17
         Top             =   270
         Width           =   1200
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   375
         Left            =   10320
         TabIndex        =   18
         Top             =   675
         Width           =   1200
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   6240
         TabIndex        =   11
         Top             =   375
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   8160
         TabIndex        =   13
         Top             =   375
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtPrice 
         Height          =   315
         Index           =   0
         Left            =   6240
         TabIndex        =   15
         Top             =   735
         Width           =   1545
         _ExtentX        =   2725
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
      Begin EMS.SmartTextBox txtPrice 
         Height          =   315
         Index           =   1
         Left            =   8160
         TabIndex        =   16
         Top             =   735
         Width           =   1545
         _ExtentX        =   2725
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
      Begin EMS.SmartTextBox txtItemNo 
         Height          =   315
         Left            =   6240
         TabIndex        =   10
         Top             =   1095
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   1
         Left            =   2550
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   735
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
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   315
         Index           =   1
         Left            =   1395
         TabIndex        =   4
         Top             =   735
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
         Index           =   0
         Left            =   2550
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   375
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
      Begin MSMask.MaskEdBox mskOrg 
         Height          =   315
         Index           =   0
         Left            =   1395
         TabIndex        =   1
         Top             =   375
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtPTypeCode 
         Height          =   315
         Left            =   1395
         TabIndex        =   7
         Top             =   1095
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtPTypeName 
         Height          =   315
         Left            =   2550
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   1095
         Width           =   2505
         _ExtentX        =   4419
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtPartName 
         Height          =   315
         Left            =   8210
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   1095
         Width           =   2505
         _ExtentX        =   4419
         _ExtentY        =   556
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
      Begin VB.Label lvlPType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสประเภทพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   165
         TabIndex        =   34
         Top             =   1155
         Width           =   1155
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   60
         TabIndex        =   33
         Top             =   435
         Width           =   1260
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1140
         TabIndex        =   32
         Top             =   795
         Width           =   180
      End
      Begin VB.Label lblPNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5190
         TabIndex        =   31
         Top             =   1155
         Width           =   960
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "บาท"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   9780
         TabIndex        =   30
         Top             =   795
         Width           =   285
      End
      Begin VB.Label lblPrice 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ราคาซื้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5610
         TabIndex        =   29
         Top             =   795
         Width           =   540
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7890
         TabIndex        =   28
         Top             =   795
         Width           =   180
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ซื้อ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5640
         TabIndex        =   27
         Top             =   420
         Width           =   510
      End
      Begin VB.Label Label6 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7890
         TabIndex        =   26
         Top             =   435
         Width           =   180
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8130
      Top             =   6615
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4830
      Left            =   0
      TabIndex        =   19
      Top             =   1640
      Width           =   11715
      _ExtentX        =   20664
      _ExtentY        =   8520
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
      FormatStyle(1)  =   "frmACCS432.frx":0000
      FormatStyle(2)  =   "frmACCS432.frx":015C
      FormatStyle(3)  =   "frmACCS432.frx":020C
      FormatStyle(4)  =   "frmACCS432.frx":02C0
      FormatStyle(5)  =   "frmACCS432.frx":0398
      FormatStyle(6)  =   "frmACCS432.frx":0450
      FormatStyle(7)  =   "frmACCS432.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS432.frx":0550
   End
End
Attribute VB_Name = "frmACCS432"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS432"
Private Const SCREEN_ID = "ACCS432"
Private Const TITLE_NAME = "สืบค้นทะเบียนคุมการซื้อสินทรัพย์ กลุ่มวัสดุคงเหลือประจำปี (อะไหล่)"
Private CountAct As Long
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"
'GRID1

Private Enum COL
   C_NO
   C_ORG_NAME
   C_PART_TYPE_CODE
   C_PART_TYPE_NAME
   C_EXP_ACC_CODE
   C_ASSET_ACC_CODE
   C_PART_CODE
   C_PART_NAME
   C_MAKE_NAME
   C_CONSIGNEE_DATE
   C_PRICE
   C_QUANTITY
   C_F128_NO
   C_COUNT
End Enum

Private mPartTypeID As String
Private mClsOrg As clsOrg
Private mCGridEX As CGridEX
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

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(Index))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(Index).Enabled Then mskDate(Index).SetFocus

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
   Call SetEnable
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdClear_Click", gErrhandler.LastErrMsg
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

Private Sub cmdFind_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnCmdOrgClick(mskOrg(Index), txtOrgName(Index))
   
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

Private Sub cmdFindPTypeCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Dim frm As frmEMSS628
Set frm = New frmEMSS628

   Load frm
   frm.show vbModal
   If frm.Choose Then
      txtPTypeCode.Text = frm.TypeCode
      txtPTypeName.Text = frm.TypeName
      mPartTypeID = frm.TypeID
   End If
   Unload frm
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindPTypeCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPartCode_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS831
   Dim part As clsPart
   
   Set frm = New frmEMSS831
   frm.gRegisterdPart = False
   If Len(txtPTypeCode.Text) <> 0 Then
      frm.gPartTypeCode = txtPTypeCode.Text
   End If
   Load frm
   
   frm.show vbModal
   If frm.gConfirm Then
      Set part = frm.gClsPart
      txtPTypeCode.Text = part.PartTypeCode
      txtPTypeName.Text = part.PartTypeName
      txtItemNo.Text = part.PartCode
      txtPartName.Text = part.PartName
      'txtPartName.Text
   End If
   Unload frm
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPartCode_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   
   Dim mErrCode As Long
   Dim cls As clsPrintGrid
   
   Dim sCondition As String
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.InitGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   
   cls.ColumnFormat = "1|4|2|3|2|2|3|3|3|2|2|2"
   
   sCondition = "เงื่อนไข: ศูนย์เครื่องจักรกล " & mskOrg(0).Text
   
   If mskOrg(0).Text <> mskOrg(1).Text And mskOrg(1).Text <> gConstOrgFormat Then
      sCondition = sCondition & " ถึง " & mskOrg(1).Text
   Else
      sCondition = sCondition & " " & txtOrgName(0).Text
   End If
   
   sCondition = sCondition & IIf(Len(txtPTypeCode.Text) > 0, " รหัสประเภทพัสดุ : " & txtPTypeCode.Text & " " & txtPTypeName.Text, "")
   sCondition = sCondition & IIf(Len(txtItemNo.Text) > 0, " หมายเลขพัสดุ : " & txtItemNo.Text & " " & txtPartName.Text, "")
   sCondition = sCondition & " วันที่ : " & mskDate(0).Text & IIf(mskDate(0).Text <> mskDate(1).Text, " ถึง " & mskDate(1).Text, "")
   If Len(txtPrice(0).Text) > 0 Then
      sCondition = sCondition & " ราคาซื้อ : " & txtPrice(0).Text & IIf(Len(txtPrice(1).Text) > 0, " ถึง " & txtPrice(1).Text, "")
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

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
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
   
   Me.tag = SCREEN_ID

   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdCalen(1).Picture = LoadResPicture("CALENDAR", 0)
   mskOrg(0).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName(0).Text = gUser.org_name
   mskOrg(1).Text = gConstOrgFormat
   txtOrgName(1).Text = ""
   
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
   mskOrg(0).tabIndex = Index
   Index = Index + 1
   cmdFind(0).tabIndex = Index
   Index = Index + 1
   
   mskOrg(1).tabIndex = Index
   Index = Index + 1
   cmdFind(1).tabIndex = Index
   Index = Index + 1
   
   txtPTypeCode.tabIndex = Index
   Index = Index + 1
   cmdFindPTypeCode.tabIndex = Index
   Index = Index + 1
   
   mskDate(0).tabIndex = Index
   Index = Index + 1
   cmdCalen(0).tabIndex = Index
   Index = Index + 1
   
   mskDate(1).tabIndex = Index
   Index = Index + 1
   cmdCalen(1).tabIndex = Index
   Index = Index + 1
      
   txtPrice(0).tabIndex = Index
   Index = Index + 1
   txtPrice(1).tabIndex = Index
   Index = Index + 1
   
   txtItemNo.tabIndex = Index
   Index = Index + 1
   cmdPartCode.tabIndex = Index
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

   If grdData.rowCount <= 0 Then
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

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทพัสดุ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชีค่าใช้จ่าย", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชีสินทรัพย์", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 3, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ซื้อ (วันที่ตรวจรับ)", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาซื้อ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ซื้อ", 3, jgexAlignRight)
   
   m_TotalWidth = 25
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

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
   Set cls = New clsPipeData
   LoadData = False
   mCArray.Clear
   mCGridEX.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FROM", Unformat_Org(mskOrg(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(mskOrg(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PART_TYPE_ID", mPartTypeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PART_CODE", Trim$(txtItemNo.Text)) Then GoTo BEFORE_EXIT
   
   If mskDate(0).Text <> gConstMskDate Then
      If Not SASDAddVar(gSaSc, pSASD, "DATE_FROM", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "DATE_TO", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If val(UnFormat_Number(txtPrice(1).Text)) > 0 Then
      If Not SASDAddVar(gSaSc, pSASD, "PRICE_FROM", UnFormat_Number(txtPrice(0).Text)) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "PRICE_TO", UnFormat_Number(txtPrice(1).Text)) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "A4_SrhRegPart", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
     
   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode) Then GoTo BEFORE_EXIT
   
   ReDim pData(COL.C_COUNT) As String

   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_PART_TYPE_NAME, "PART_TYPE_NAME")
   Call cls.SetValue(COL.C_PART_TYPE_CODE, "PART_TYPE_CODE")
   Call cls.SetValue(COL.C_EXP_ACC_CODE, "EXP_ACC_CODE")
   Call cls.SetValue(COL.C_ASSET_ACC_CODE, "ASSET_ACC_CODE")
   Call cls.SetValue(COL.C_PART_CODE, "PART_CODE")
   Call cls.SetValue(COL.C_PART_NAME, "PART_NAME")
   Call cls.SetValue(COL.C_MAKE_NAME, "MAKE_NAME")
   Call cls.SetValue(COL.C_CONSIGNEE_DATE, "CONSIGNEE_DATE")
   Call cls.SetValue(COL.C_PRICE, "PRICE")
   Call cls.SetValue(COL.C_QUANTITY, "QUANTITY")
   Call cls.SetValue(COL.C_F128_NO, "F128_NO")

   For i = 0 To rowCount - 1
      pData(COL.C_NO) = i + 1
      pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pData(COL.C_PART_TYPE_NAME) = cls.GetValue(COL.C_PART_TYPE_NAME)
      pData(COL.C_PART_TYPE_CODE) = cls.GetValue(COL.C_PART_TYPE_CODE)
      pData(COL.C_EXP_ACC_CODE) = cls.GetValue(COL.C_EXP_ACC_CODE)
      pData(COL.C_ASSET_ACC_CODE) = cls.GetValue(COL.C_ASSET_ACC_CODE)
      pData(COL.C_PART_CODE) = cls.GetValue(COL.C_PART_CODE)
      pData(COL.C_PART_NAME) = cls.GetValue(COL.C_PART_NAME)
      pData(COL.C_MAKE_NAME) = cls.GetValue(COL.C_MAKE_NAME)
      pData(COL.C_CONSIGNEE_DATE) = ThaiDate(cls.GetValue(COL.C_CONSIGNEE_DATE))
      pData(COL.C_PRICE) = Format_Number(cls.GetValue(COL.C_PRICE))
      pData(COL.C_QUANTITY) = cls.GetValue(COL.C_QUANTITY)
      pData(COL.C_F128_NO) = cls.GetValue(COL.C_F128_NO)

      mCArray.Add pData
   Next i

   mCGridEX.Rebind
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


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS432 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadGetPartType() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sOption As Long
   
   LoadGetPartType = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "PART_TYPE_CODE", Trim$(txtPTypeCode.Text)) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E6_GetPartType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not val(gSaSc.SASDGetValue(rcode, "RET_CODE")) = RET_OK Then
      Call GetResMsg(0, GetMsg(No_Data_Found) & lvlPType.Caption, , vbExclamation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   
   txtPTypeName.Text = SASDGetValue(gSaSc, rcode, "PART_TYPE_NAME[0]")
   mPartTypeID = SASDGetValue(gSaSc, rcode, "PART_TYPE_ID[0]")
   
   LoadGetPartType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetPartType")
   Err.Raise gErrhandler.LastErrNo, "LoadGetPartType", gErrhandler.LastErrMsg
End Function

Private Function LoadGetPartCode() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim sOption As Long
   
   LoadGetPartCode = False
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "PART_CODE", Trim$(txtItemNo.Text)) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E6_GetPart", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not val(gSaSc.SASDGetValue(rcode, "RET_CODE")) = RET_OK Then
      Call GetResMsg(0, GetMsg(No_Data_Found) & lblPNo.Caption, , vbExclamation, MSG_TITLE_INFORMATION)
      GoTo BEFORE_EXIT
   End If
   
   txtPTypeName.Text = SASDGetValue(gSaSc, rcode, "PART_TYPE_NAME[0]")
   txtPTypeCode.Text = SASDGetValue(gSaSc, rcode, "PART_TYPE_CODE[0]")
   mPartTypeID = SASDGetValue(gSaSc, rcode, "PART_TYPE_ID[0]")
   txtPartName.Text = SASDGetValue(gSaSc, rcode, "PART_NAME[0]")
   
   LoadGetPartCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadGetPartCode")
   Err.Raise gErrhandler.LastErrNo, "LoadGetPartCode", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   Dim eERR As Enum_ErrorType
   ValidateData = False

   If Not AccValidate_Org_FromTo_Ex(mskOrg(0), txtOrgName(0), mskOrg(1), txtOrgName(1), lblOrg.Caption & "(จาก)", lblOrg.Caption & "(ถึง)", True, , eERR) Then
      mLock.UnlockUI
      If eERR = ERR_TYPE_FROM Then
         If mskOrg(0).Enabled And mskOrg(0).Visible Then mskOrg(0).SetFocus
      Else
         If mskOrg(1).Enabled And mskOrg(1).Visible Then mskOrg(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), lblDate.Caption & "(จาก)", lblDate.Caption & "(ถึง)", True) Then
      mLock.UnlockUI
      If mskDate(0).Enabled And mskDate(0).Visible Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtPTypeCode.Text <> "" And txtPTypeName.Text = "" Then
      If Not LoadGetPartType Then
         mLock.UnlockUI
         If txtPTypeCode.Enabled And txtPTypeCode.Visible Then txtPTypeCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If UnFormat_Number(txtPrice(0).Text) <> Format_Number(0) And UnFormat_Number(txtPrice(1).Text) = Format_Number(0) Then
      txtPrice(1).Text = txtPrice(0).Text
   End If
   
   If UnFormat_Number(txtPrice(0).Text) = Format_Number(0) And UnFormat_Number(txtPrice(1).Text) <> Format_Number(0) Then
      txtPrice(0).Text = Format_Number(0)
   End If
   
   If Not AccValidate_Number_FromTo(UnFormat_Number(txtPrice(0).Text), UnFormat_Number(txtPrice(1).Text), lblPrice.Caption & "(จาก)", lblPrice.Caption & "(ถึง)", , False) Then
      mLock.UnlockUI
      If txtPrice(0).Enabled And txtPrice(0).Visible Then txtPrice(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateData = True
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
      
   Call ClearGrid
   
   mskOrg(0).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName(0).Text = gUser.org_name
   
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
   
   cmdPrint.Enabled = False
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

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

Private Sub mskOrg_Change(Index As Integer)
On Error GoTo ErrHandle
   
   mskOrg(Index).tag = ""
   txtOrgName(Index).Text = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskOrg(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not Trim$(mskOrg(Index)) = gConstOrgFormat Then
      If GetOrg_Acc(mClsOrg, mskOrg(Index)) Then
         mskOrg(Index).Text = mClsOrg.ORG_FULLCODE
         txtOrgName(Index).Text = mClsOrg.org_name
      Else
         mskOrg(Index).Text = gConstOrgFormat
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

Private Sub txtItemNo_Change()
On Error GoTo ErrHandle
   txtPartName.Text = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtItemNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtItemNo_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtItemNo)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtItemNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_Change(Index As Integer)
On Error GoTo ErrHandle
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPrice_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPrice(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPrice_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPTypeCode_Change()
On Error GoTo ErrHandle
   txtPTypeName.Text = ""
   mPartTypeID = ""
   txtItemNo.Text = ""
   txtPartName.Text = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPTypeCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPTypeCode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPTypeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Len(txtPTypeCode.Text) = 0 Then
      Call GetResMsg(0, "กรุณากรอกข้อมูลรหัสประเภทพัสดุ", , vbExclamation, MSG_TITLE_INFORMATION)
      txtPTypeCode.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtPTypeCode.Text) < 2 Then
      Call GetResMsg(0, "รหัสประเภทพัสดุต้องมีจำนวน 2 ตัวอักษร", , vbExclamation, MSG_TITLE_INFORMATION)
      txtPTypeCode.Text = ""
      GoTo BEFORE_EXIT
   End If
   If LoadGetPartType Then GoTo BEFORE_EXIT
   txtPTypeCode.Text = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtPTypeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
