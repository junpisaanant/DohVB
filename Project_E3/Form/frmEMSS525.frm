VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMask32.ocx"
Begin VB.Form frmEMSS525 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสารแก้ไขการปรับปรุงสินทรัพย์"
   ClientHeight    =   6270
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   8850
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6270
   ScaleWidth      =   8850
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   90
      TabIndex        =   26
      Top             =   5865
      Width           =   1100
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   7675
      TabIndex        =   27
      Top             =   5865
      Width           =   1100
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3150
      Left            =   60
      TabIndex        =   25
      Top             =   2640
      Width           =   8715
      _ExtentX        =   15372
      _ExtentY        =   5556
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS525.frx":0000
      FormatStyle(2)  =   "frmEMSS525.frx":015C
      FormatStyle(3)  =   "frmEMSS525.frx":020C
      FormatStyle(4)  =   "frmEMSS525.frx":02C0
      FormatStyle(5)  =   "frmEMSS525.frx":0398
      FormatStyle(6)  =   "frmEMSS525.frx":0450
      FormatStyle(7)  =   "frmEMSS525.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS525.frx":0550
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   2505
      Left            =   70
      TabIndex        =   28
      Top             =   60
      Width           =   8700
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2205
         TabIndex        =   4
         Top             =   945
         Width           =   375
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   315
         Index           =   2
         Left            =   2205
         TabIndex        =   10
         Top             =   1320
         Width           =   375
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   345
         Index           =   3
         Left            =   5940
         TabIndex        =   13
         Top             =   1320
         Width           =   375
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   5940
         TabIndex        =   7
         Top             =   945
         Width           =   375
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "..."
         Height          =   300
         Index           =   4
         Left            =   3150
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   600
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   2640
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   2010
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   3
         Left            =   4545
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   2010
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   4545
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   1680
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   2640
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   1680
         Width           =   315
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   7245
         TabIndex        =   24
         Top             =   570
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   7245
         TabIndex        =   23
         Top             =   210
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   1485
         TabIndex        =   0
         Top             =   240
         Width           =   2175
         _ExtentX        =   3836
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   1485
         TabIndex        =   15
         Top             =   1680
         Width           =   1125
         _ExtentX        =   1984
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
         Left            =   3390
         TabIndex        =   17
         Top             =   1680
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   1485
         TabIndex        =   19
         Top             =   2010
         Width           =   1125
         _ExtentX        =   1984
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
         Left            =   3390
         TabIndex        =   21
         Top             =   2010
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskMachineNo 
         Height          =   300
         Left            =   1485
         TabIndex        =   1
         Top             =   600
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   12
         Mask            =   "##-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDescAdderssFrom 
         Height          =   315
         Left            =   2640
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   945
         Width           =   2220
         _ExtentX        =   3916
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
      Begin EMS.SmartTextBox txtTypeCodeFrom 
         Height          =   315
         Left            =   1485
         TabIndex        =   9
         Top             =   1320
         Width           =   690
         _ExtentX        =   1217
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
      Begin EMS.SmartTextBox txtDescMachTypeFrom 
         Height          =   315
         Left            =   2640
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   1320
         Width           =   2220
         _ExtentX        =   3916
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
      Begin EMS.SmartTextBox txtTypeCodeTo 
         Height          =   315
         Left            =   5205
         TabIndex        =   12
         Top             =   1320
         Width           =   690
         _ExtentX        =   1217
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
      Begin EMS.SmartTextBox txtDescMachTypeTo 
         Height          =   315
         Left            =   6360
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   1320
         Width           =   2220
         _ExtentX        =   3916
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
      Begin MSMask.MaskEdBox MskAddressFrom 
         Height          =   315
         Left            =   1485
         TabIndex        =   3
         Top             =   945
         Width           =   690
         _ExtentX        =   1217
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtDescAdderssTo 
         Height          =   315
         Left            =   6360
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   945
         Width           =   2220
         _ExtentX        =   3916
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
      Begin MSMask.MaskEdBox MskAddressTo 
         Height          =   315
         Left            =   5205
         TabIndex        =   6
         Top             =   945
         Width           =   690
         _ExtentX        =   1217
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblOrg 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล จาก"
         ForeColor       =   &H00000000&
         Height          =   465
         Left            =   75
         TabIndex        =   38
         Top             =   900
         Width           =   1365
      End
      Begin VB.Label lblDescMachTypeFrom 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   0
         TabIndex        =   37
         Top             =   1320
         Width           =   1440
      End
      Begin VB.Label lblDescMachTypeTo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4950
         TabIndex        =   36
         Top             =   1380
         Width           =   225
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4950
         TabIndex        =   35
         Top             =   990
         Width           =   225
      End
      Begin VB.Label lblService 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลข เครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   435
         Left            =   375
         TabIndex        =   34
         Top             =   540
         Width           =   1065
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   6
         Left            =   3150
         TabIndex        =   33
         Top             =   2070
         Width           =   180
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่พร้อมใช้งาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   5
         Left            =   255
         TabIndex        =   32
         Top             =   2040
         Width           =   1185
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   555
         TabIndex        =   31
         Top             =   300
         Width           =   885
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เอกสาร"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   600
         TabIndex        =   30
         Top             =   1740
         Width           =   840
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   3150
         TabIndex        =   29
         Top             =   1740
         Width           =   180
      End
   End
End
Attribute VB_Name = "frmEMSS525"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS525"
Private Const TITLE_NAME = "ค้นหาเอกสารแก้ไขการปรับปรุงสินทรัพย์"
Private Const SCREEN_ID = "EMSS525"
Private mOVERHAUL_ID As String
Private Enum COL_GRID
   DOC_NO = 0
   DOC_DATE
   DOH_NO
   MAKE_MODEL_NAME
   ORG_NAME
   USABLE_DATE
   COST
   INCREASE_AGE
   Doc_Status
   OVERHAUL_ID
   ORG_FULLCODE
   COL_COUNT
End Enum

Private mCArray As CGrdArray
Private mCGridEx As CGridEX
Private m_Cancel As Boolean
Public Property Get gCancel() As Boolean
   gCancel = m_Cancel
End Property

Public Property Get gOVERHAUL_ID() As String
   gOVERHAUL_ID = mOVERHAUL_ID
End Property
'#################################################################################################
'##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
'#################################################################################################
'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------
Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
 
   Call ClearField
   mLock.UnlockUI
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   If mCArray.ItemCount <> 0 Then
      mOVERHAUL_ID = mCArray.data(grdData.RowIndex(grdData.row), COL_GRID.OVERHAUL_ID)
      m_Cancel = False
      Unload Me
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Unload Me
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   Call ClickCalendar(mskDate(Index))
   Me.Enabled = True
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, DescAdderss As SmartTextBox)
On Error GoTo ErrHandle
Dim frm As frmEMSS815
Dim sOrgCode As String
Set frm = New frmEMSS815

frm.gAMPHUR_LEVEL = "Y"
frm.gService_Type = gUser.Org_Level
frm.gService_Option = gOrgIntType.Internal
frm.gWITH_IN_ORG_LOGIN = FLAG_N
frm.gINCLUDE_SUB_ORG = FLAG_Y
frm.gCase = gConstCaseE8_EMSS805
frm.gSCREEN_ID = "EMSS815"
frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
frm.show vbModal
If Not frm.SelectCancel Then
   sOrgCode = frm.gOrg_Code
   sOrgCode = sOrgCode & "-" & frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.tag = frm.gOrg_ID
   DescAdderss.Text = frm.gOrg_Name
   mLock.UnlockUI
   If mskAd.Enabled Then mskAd.SetFocus
End If

Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub ShowPopUpMachineType(typeCode As SmartTextBox, typeDesc As SmartTextBox)
On Error GoTo ErrHandle
Dim t As SmartTextBox
Set t = typeCode
Dim frm As frmEMSS814 'ค้นรหัสประเภท
Set frm = New frmEMSS814
frm.gCase = gConstCaseTYPE_MACHINE
frm.gSCREEN_ID = "EMSS814"
frm.gTITLE_NAME = "ค้นหารหัสเครื่องจักรกล"
Load frm
If frm.gLoadForm Then
   frm.show vbModal
   If frm.gConfirm Then
      typeCode.Text = frm.gEQ_TYPE_CODE
      typeDesc.Text = frm.gEQ_TYPE_NAME
   End If
End If
Unload frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachineType")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpMachineType", gErrhandler.LastErrMsg
End Sub

Private Sub cmdFind_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Index = 0 Then
      Call ShowPopUpOrg_Addresss(MskAddressFrom, txtDescAdderssFrom)
      mLock.UnlockUI
      If MskAddressFrom.Enabled Then MskAddressFrom.SetFocus
   ElseIf Index = 1 Then
      Call ShowPopUpOrg_Addresss(MskAddressTo, txtDescAdderssTo)
      mLock.UnlockUI
      If MskAddressTo.Enabled Then MskAddressTo.SetFocus
   ElseIf Index = 2 Then
      Call ShowPopUpMachineType(txtTypeCodeFrom, txtDescMachTypeFrom) 'หารหัสประเภทเครื่องจักรกล
      mLock.UnlockUI
      If txtTypeCodeFrom.Enabled Then txtTypeCodeFrom.SetFocus
   ElseIf Index = 3 Then
      Call ShowPopUpMachineType(txtTypeCodeTo, txtDescMachTypeTo) 'หารหัสประเภทเครื่องจักรกล
      mLock.UnlockUI
      If txtTypeCodeTo.Enabled Then txtTypeCodeTo.SetFocus
   ElseIf Index = 4 Then
      If Not SelectDOH Then
         GoTo BEFORE_EXIT
      End If
   End If
   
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
Private Function SelectDOH() As Boolean
   On Error GoTo ErrHandle
   SelectDOH = False
   Dim strNo As String
   frmEMSS_301.show vbModal
   If frmEMSS_301.gConfirm Then
      strNo = Format_Machine(frmEMSS_301.gDOH_NO, False)
      If Len(strNo) = 8 Then
         If gCurrBudgetEquipType <> gBudgetEquipType.Gov_Code Then
            MsgBox GetMsg(Invalid_Data, "เครื่องจักรกล (" & gBudgetEquipType.Gov_Desc & ") ")
            GoTo BEFORE_EXIT
         End If
      ElseIf Len(strNo) = 9 Then
         If gCurrBudgetEquipType <> gBudgetEquipType.NonGov_Code Then
            MsgBox GetMsg(Invalid_Data, "เครื่องจักรกล (" & gBudgetEquipType.NonGov_Desc & ") ")
            GoTo BEFORE_EXIT
         End If
      End If
'      mDOH_ID = frmEMSS_301.gDOH_ID
      mskMachineNo.Text = frmEMSS_301.gDOH_NO
   End If
   Unload frmEMSS_301
   SelectDOH = True
BEFORE_EXIT:
   Unload frmEMSS_301
   Me.Enabled = True
   If mskMachineNo.Enabled Then
      mskMachineNo.SetFocus
   End If
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not Validate_Date(mskDate(0).Text, False, , "เอกสาร จาก", , False) Then
      mLock.UnlockUI
      If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(1).Text, False, , "เอกสาร ถึง", , False) Then
      mLock.UnlockUI
      If mskDate(1).Enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(2).Text, False, , "วันที่พร้อมใช้งาน จาก", , False) Then
      mLock.UnlockUI
      If mskDate(2).Enabled Then mskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(3).Text, False, , "วันที่พร้อมใช้งาน ถึง", , False) Then
      mLock.UnlockUI
      If mskDate(3).Enabled Then mskDate(3).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not MySearchClick Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   If grdData.ItemCount > 0 Then
      cmdChoose.Enabled = True
   Else
      cmdChoose.Enabled = False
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

Private Sub cmdView4_Click()

End Sub

'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   Dim i As Integer
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call initGrid
   cmdChoose.Enabled = False
  
   Screen.MousePointer = vbDefault

    For i = 0 To cmdDate.count - 1
        cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
    Next i
   m_Cancel = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mCArray = Nothing
   Set mCGridEx = Nothing

   Set mLock = Nothing
   Screen.MousePointer = vbDefault
   Set frmEMSS525 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      
      If obj.name = mskDate(0).name Then
         If TypeOf obj Is MaskEdBox Then
            If obj.Text <> gConstMskDate Then
               obj.Text = gConstMskDate
            End If
         End If
      End If
      
       If obj.name = mskMachineNo.name Then
         obj.Text = gConstMachineFormat9
       End If
       
       If obj.name = MskAddressFrom.name Or obj.name = MskAddressTo.name Then
         obj.Text = gConstOrgAddressFormat
       End If
   Next
   mCArray.Clear
   mCGridEx.Rebind
   cmdChoose.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CGrdArray
   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่จัดทำ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ/รุ่น", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกลต้นสังกัด", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่พร้อมใช้งาน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มูลค่า", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุการใช้งาน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OVERHAUL_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_FULLCODE", 0, jgexAlignCenter, jgexNoButton, , False)
   m_TotalWidth = 32
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(COL_GRID.COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , True)
   Call mCGridEx.Rebind
     
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Function MySearchClick() As Boolean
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
   Dim pCode As String
   Dim pMsg As String
   Dim pMsgThai As String
   Dim temp As String
   Dim blnOver As Boolean
   Dim blnEOF As Boolean
   
   Dim out_OVERHAUL_ID As String
   Dim out_DOC_NO As String
   Dim out_doc_date As String
   Dim out_doh_no As String
   Dim out_MAKE_MODEL_NAME As String
   Dim out_ORG_FULLCODE As String
   Dim out_ORG_NAME As String
   Dim out_USABLE_DATE As String
   Dim out_COST As String
   Dim out_INCREASE_AGE As String
   Dim out_DOC_STATUS As String

   Dim lng_OVERHAUL_ID As Long
   Dim lng_DOC_NO As Long
   Dim lng_doc_date As Long
   Dim lng_doh_no As Long
   Dim lng_MAKE_MODEL_NAME As Long
   Dim lng_ORG_FULLCODE As Long
   Dim lng_ORG_NAME As Long
   Dim lng_USABLE_DATE As Long
   Dim lng_COST As Long
   Dim lng_INCREASE_AGE As Long
   Dim lng_DOC_STATUS As Long

   MySearchClick = False
   strServiceName = "E5_SrhAdjOverhaul"
   mCArray.Clear
   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If txtDocNo.Text <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "DOC_NO", txtDocNo.Text) Then
         GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar(gSASc, lngSin, "DOC_NO_LIKE", "Y") Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate(0).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "DOC_DATE_FROM", DateDMY2YMD(Trim$(mskDate(0).Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate(1).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "DOC_DATE_TO", DateDMY2YMD(Trim$(mskDate(1).Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If

   If mskMachineNo.Text <> gConstMachineFormat9 Then
      If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Replace(mskMachineNo.Text, "-", "")) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not Global_Validate_OrgCode_FromTo(MskAddressFrom, MskAddressTo, txtDescAdderssFrom, txtDescAdderssTo, False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_FULLCODE_FROM", SmartIIf(MskAddressFrom.Text = gConstOrgFormat, "", Format_Org(MskAddressFrom.Text, False))) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_FULLCODE_TO", SmartIIf(MskAddressTo.Text = gConstOrgFormat, "", Format_Org(MskAddressTo.Text, False))) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not Global_Validate_EQ_Type_Code_FromTo(txtTypeCodeFrom, txtTypeCodeTo, txtDescMachTypeFrom, txtDescMachTypeTo, False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE_FROM", txtTypeCodeFrom.Text) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE_TO", txtTypeCodeTo.Text) Then
      GoTo BEFORE_EXIT
   End If

   If mskDate(2).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "USABLE_DATE_FROM", DateDMY2YMD(Trim$(mskDate(2).Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mskDate(3).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, lngSin, "USABLE_DATE_TO", DateDMY2YMD(Trim$(mskDate(3).Text))) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
    lng_OVERHAUL_ID = 1
    lng_DOC_NO = 1
    lng_doc_date = 1
    lng_doh_no = 1
    lng_MAKE_MODEL_NAME = 1
    lng_ORG_FULLCODE = 1
    lng_ORG_NAME = 1
    lng_USABLE_DATE = 1
    lng_COST = 1
    lng_INCREASE_AGE = 1
    lng_DOC_STATUS = 1

   out_OVERHAUL_ID = SASDGetValue(gSASc, lngSout, "ADJ_OVERHAUL_ID")
   out_DOC_NO = SASDGetValue(gSASc, lngSout, "DOC_NO")
   out_doc_date = SASDGetValue(gSASc, lngSout, "DOC_DATE")
   out_doh_no = SASDGetValue(gSASc, lngSout, "DOH_NO")
   out_MAKE_MODEL_NAME = SASDGetValue(gSASc, lngSout, "MAKE_MODEL_NAME")
   out_ORG_FULLCODE = SASDGetValue(gSASc, lngSout, "ORG_FULLCODE")
   out_ORG_NAME = SASDGetValue(gSASc, lngSout, "ORG_NAME")
   out_USABLE_DATE = SASDGetValue(gSASc, lngSout, "USABLE_DATE_TO")
   out_COST = SASDGetValue(gSASc, lngSout, "COST_TO")
   out_INCREASE_AGE = SASDGetValue(gSASc, lngSout, "INCREASE_AGE_TO")
   out_DOC_STATUS = SASDGetValue(gSASc, lngSout, "DOC_STATUS")

   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(COL_GRID.COL_COUNT - 1) As String
   For i = 1 To lngRecordCount
      lngRow = i - 1
      pData(COL_GRID.DOC_NO) = Trim$(GetParam(out_DOC_NO, lng_DOC_NO, blnEOF))
      pData(COL_GRID.DOC_DATE) = Trim$(GetParam(out_doc_date, lng_doc_date, blnEOF))
      pData(COL_GRID.DOH_NO) = Trim$(GetParam(out_doh_no, lng_doh_no, blnEOF))
      pData(COL_GRID.MAKE_MODEL_NAME) = Trim$(GetParam(out_MAKE_MODEL_NAME, lng_MAKE_MODEL_NAME, blnEOF))
      pData(COL_GRID.ORG_NAME) = Trim$(GetParam(out_ORG_NAME, lng_ORG_NAME, blnEOF))
      pData(COL_GRID.USABLE_DATE) = Trim$(GetParam(out_USABLE_DATE, lng_USABLE_DATE, blnEOF))
      pData(COL_GRID.COST) = Trim$(GetParam(out_COST, lng_COST, blnEOF))
      pData(COL_GRID.INCREASE_AGE) = Trim$(GetParam(out_INCREASE_AGE, lng_INCREASE_AGE, blnEOF))
      pData(COL_GRID.Doc_Status) = Trim$(GetParam(out_DOC_STATUS, lng_DOC_STATUS, blnEOF))
      pData(COL_GRID.OVERHAUL_ID) = Trim$(GetParam(out_OVERHAUL_ID, lng_OVERHAUL_ID, blnEOF))
      pData(COL_GRID.ORG_FULLCODE) = Trim$(GetParam(out_ORG_FULLCODE, lng_ORG_FULLCODE, blnEOF))
      
      If pData(COL_GRID.DOC_DATE) <> "" Then
         pData(COL_GRID.DOC_DATE) = ThaiDate(pData(COL_GRID.DOC_DATE))
      End If
      
      If pData(COL_GRID.DOH_NO) <> "" Then
         pData(COL_GRID.DOH_NO) = Format_Machine(pData(COL_GRID.DOH_NO))
      End If
      
      If pData(COL_GRID.ORG_NAME) <> "" Then
         pData(COL_GRID.ORG_NAME) = Format_OrgAddress(pData(COL_GRID.ORG_FULLCODE)) & ":" & pData(COL_GRID.ORG_NAME)
      End If
      
      If pData(COL_GRID.USABLE_DATE) <> "" Then
         pData(COL_GRID.USABLE_DATE) = ThaiDate(pData(COL_GRID.USABLE_DATE))
      End If
      
      If pData(COL_GRID.COST) <> "" Then
         pData(COL_GRID.COST) = Format_Number(pData(COL_GRID.COST), 2, True)
      End If

      If pData(COL_GRID.Doc_Status) = ADJ_DOC_STATUS_O Then
         pData(COL_GRID.Doc_Status) = ADJ_STATUS_O
      ElseIf pData(COL_GRID.Doc_Status) = ADJ_DOC_STATUS_S Then
         pData(COL_GRID.Doc_Status) = ADJ_STATUS_S
      ElseIf pData(COL_GRID.Doc_Status) = ADJ_DOC_STATUS_C Then
         pData(COL_GRID.Doc_Status) = ADJ_STATUS_C
      Else
         pData(COL_GRID.Doc_Status) = "ไม่ยืนยันปรับปรุงสินทรัพย์"
      End If

      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   Next i
   
   mCGridEx.Rebind
   
   MySearchClick = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Function

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If mCArray.ItemCount <> 0 Then
      mOVERHAUL_ID = mCArray.data(grdData.RowIndex(grdData.row), COL_GRID.OVERHAUL_ID)
      m_Cancel = False
      Unload Me
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressFrom_Change()
On Error GoTo ErrHandle
   
   txtDescAdderssFrom.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressFrom_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim OrgCode As String
   Dim OrgSubCode As String
   Dim OrgName As String
   Dim OrgID As String
   
   If Not GetOrg(OrgCode, OrgSubCode, OrgID, OrgName, Format_Org(MskAddressFrom.Text, False)) Then
      txtDescAdderssFrom.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtDescAdderssFrom.Text = OrgName
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressFrom_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressTo_Change()
On Error GoTo ErrHandle
   
   txtDescAdderssTo.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskAddressTo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Dim OrgCode As String
   Dim OrgSubCode As String
   Dim OrgName As String
   Dim OrgID As String
   
   If Not GetOrg(OrgCode, OrgSubCode, OrgID, OrgName, Format_Org(MskAddressTo.Text, False)) Then
      txtDescAdderssTo.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   txtDescAdderssTo.Text = OrgName
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskAddressTo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCodeFrom_Change()
On Error GoTo ErrHandle
   
   txtDescMachTypeFrom.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeFrom_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCodeFrom_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim EqTypeCode As String
   Dim EqTypeName As String
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   EqTypeCode = txtTypeCodeFrom.Text
   
   If Len(EqTypeCode) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสประเภทเครื่องจักรกล จาก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtTypeCodeFrom.Enabled Then
         txtTypeCodeFrom.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEquipType(EqTypeCode, EqTypeName) Then
      GoTo BEFORE_EXIT
   End If
   
   txtDescMachTypeFrom.Text = EqTypeName
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeFrom_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeCodeTo_Change()
On Error GoTo ErrHandle
   
   txtDescMachTypeTo.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetEquipType(ByVal EqTypeCode As String, ByRef EqTypeName As String) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngCode As Long
   Dim strMsg As String
   Dim strServiceName As String

   GetEquipType = False
   
   strServiceName = "E1_GetEquipType"

   lngSin = gSASc.SASDAlloc
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.SASDAddVar(gSASc, lngSin, "EQ_TYPE_CODE", EqTypeCode) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not modUtil.CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   EqTypeName = SASDGetValue(gSASc, lngSout, "EQ_TYPE_NAME")
   
   GetEquipType = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipType")
   err.Raise gErrhandler.LastErrNo, "GetEquipType", gErrhandler.LastErrMsg
End Function

Private Sub txtTypeCodeTo_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim EqTypeCode As String
   Dim EqTypeName As String
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   EqTypeCode = txtTypeCodeTo.Text
   
   If Len(EqTypeCode) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสประเภทเครื่องจักรกล ถึง"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtTypeCodeTo.Enabled Then
         txtTypeCodeTo.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not GetEquipType(EqTypeCode, EqTypeName) Then
      GoTo BEFORE_EXIT
   End If
   
   txtDescMachTypeTo.Text = EqTypeName
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeCodeTo_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
