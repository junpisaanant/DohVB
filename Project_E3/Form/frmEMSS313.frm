VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS313 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS313.frx":0000
   ClientHeight    =   6885
   ClientLeft      =   2280
   ClientTop       =   2145
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6885
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame4 
      BackColor       =   &H00FFFFFF&
      Caption         =   "หน่วยบริการ"
      Height          =   735
      Left            =   120
      TabIndex        =   0
      Top             =   150
      Width           =   11415
      Begin VB.CommandButton cmdServiceCenterEdit 
         Caption         =   "แก้ไข"
         Height          =   300
         Left            =   10200
         TabIndex        =   37
         Top             =   270
         Width           =   1100
      End
      Begin VB.CheckBox chkServiceCenter 
         BackColor       =   &H00FFFFFF&
         Caption         =   "มีหน่วยบริการหล่อลื่น"
         Enabled         =   0   'False
         ForeColor       =   &H00FF0000&
         Height          =   315
         Left            =   300
         TabIndex        =   1
         Top             =   270
         Width           =   1845
      End
      Begin EMS.SmartTextBox txtServiceCenterRemark 
         Height          =   315
         Left            =   3150
         TabIndex        =   2
         Top             =   270
         Visible         =   0   'False
         Width           =   5205
         _ExtentX        =   9181
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Locked          =   -1  'True
         MaxValue        =   0
         MaxLength       =   250
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         ForeColor       =   -2147483630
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
      Begin VB.CommandButton cmdServiceCenterSave 
         Caption         =   "บันทึก"
         Height          =   300
         Left            =   9090
         TabIndex        =   3
         Top             =   270
         Width           =   1100
      End
      Begin VB.CommandButton cmdServiceCenterCancel 
         Caption         =   "ยกเลิก"
         Height          =   300
         Left            =   10200
         TabIndex        =   38
         Top             =   270
         Width           =   1100
      End
      Begin VB.Label lblServiceCenterRemark 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   375
         Left            =   2250
         TabIndex        =   36
         Top             =   300
         Visible         =   0   'False
         Width           =   855
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   2235
      Left            =   120
      TabIndex        =   5
      Top             =   4110
      Width           =   11415
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   315
         Left            =   60
         TabIndex        =   33
         Top             =   180
         Width           =   4395
         Begin VB.OptionButton optNonGov 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เงินทุนหมุนเวียน"
            Height          =   285
            Left            =   30
            TabIndex        =   6
            Top             =   0
            Width           =   2025
         End
         Begin VB.OptionButton optGov 
            BackColor       =   &H00FFFFFF&
            Caption         =   "นอกเงินทุนหมุนเวียน"
            Height          =   285
            Left            =   2190
            TabIndex        =   7
            Top             =   0
            Width           =   2145
         End
      End
      Begin VB.CommandButton cmdMachineID 
         Caption         =   "..."
         Height          =   300
         Left            =   3330
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   570
         Width           =   300
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   645
         Left            =   1710
         TabIndex        =   13
         Top             =   945
         Width           =   9585
         _ExtentX        =   16907
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
         MultiLine       =   -1  'True
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtMachineType 
         Height          =   315
         Left            =   5250
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   570
         Width           =   2505
         _ExtentX        =   4419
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
      Begin EMS.SmartTextBox txtMachineBrand 
         Height          =   315
         Left            =   8190
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   570
         Width           =   1455
         _ExtentX        =   2566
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
      Begin EMS.SmartTextBox txtMachineRelease 
         Height          =   315
         Left            =   10020
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   570
         Width           =   1275
         _ExtentX        =   2249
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
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9360
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   1650
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "01/10/2546 08:30:00"
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtUpdater 
         Height          =   315
         Left            =   6480
         TabIndex        =   21
         TabStop         =   0   'False
         Top             =   1650
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "LOGIN_NAME"
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtCreateDate 
         Height          =   315
         Left            =   3360
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   1650
         Width           =   1605
         _ExtentX        =   2831
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "01/10/2546 08:30:00"
         ForeColor       =   -2147483630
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
      Begin EMS.SmartTextBox txtCreater 
         Height          =   315
         Left            =   720
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   1650
         Width           =   1620
         _ExtentX        =   2858
         _ExtentY        =   556
         BorderWidth     =   0
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   "LOGIN_NAME"
         ForeColor       =   -2147483630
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
      Begin MSMask.MaskEdBox mskMacineCode 
         Height          =   300
         Left            =   1710
         TabIndex        =   8
         Top             =   570
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         PromptChar      =   "_"
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00EECCAA&
         BorderStyle     =   0  'None
         Height          =   315
         Left            =   120
         TabIndex        =   34
         Top             =   180
         Width           =   3195
      End
      Begin VB.Label lblMachineID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         ForeColor       =   &H00FF0000&
         Height          =   375
         Left            =   120
         TabIndex        =   32
         Top             =   600
         Width           =   1575
      End
      Begin VB.Label lblMachineType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชนิดของเครื่องจักรกล"
         Height          =   375
         Left            =   3720
         TabIndex        =   31
         Top             =   570
         Width           =   1515
      End
      Begin VB.Label lblMachineBrand 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ยี่ห้อ"
         Height          =   375
         Left            =   7770
         TabIndex        =   30
         Top             =   570
         Width           =   375
      End
      Begin VB.Label lblMachineRelease 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รุ่น"
         Height          =   315
         Left            =   9720
         TabIndex        =   29
         Top             =   570
         Width           =   255
      End
      Begin VB.Label lblNote 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   375
         Left            =   840
         TabIndex        =   28
         Top             =   900
         Width           =   855
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   375
         Left            =   5640
         TabIndex        =   27
         Top             =   1650
         Width           =   735
      End
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   375
         Left            =   8280
         TabIndex        =   26
         Top             =   1650
         Width           =   975
      End
      Begin VB.Label lblCreateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   375
         Left            =   2520
         TabIndex        =   25
         Top             =   1650
         Width           =   735
      End
      Begin VB.Label lblCreater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   255
         Left            =   120
         TabIndex        =   24
         Top             =   1650
         Width           =   495
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10440
      TabIndex        =   18
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9300
      TabIndex        =   17
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2400
      TabIndex        =   16
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1260
      TabIndex        =   15
      Top             =   6480
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   14
      Top             =   6480
      Width           =   1100
   End
   Begin GridEX20.GridEX grdData 
      Height          =   2895
      Left            =   90
      TabIndex        =   4
      Top             =   1200
      Width           =   11445
      _ExtentX        =   20188
      _ExtentY        =   5106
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
      ColumnsCount    =   8
      Column(1)       =   "frmEMSS313.frx":0005
      Column(2)       =   "frmEMSS313.frx":0129
      Column(3)       =   "frmEMSS313.frx":023D
      Column(4)       =   "frmEMSS313.frx":0351
      Column(5)       =   "frmEMSS313.frx":044D
      Column(6)       =   "frmEMSS313.frx":0545
      Column(7)       =   "frmEMSS313.frx":0645
      Column(8)       =   "frmEMSS313.frx":0749
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS313.frx":0855
      FormatStyle(2)  =   "frmEMSS313.frx":09B1
      FormatStyle(3)  =   "frmEMSS313.frx":0A61
      FormatStyle(4)  =   "frmEMSS313.frx":0B15
      FormatStyle(5)  =   "frmEMSS313.frx":0BED
      FormatStyle(6)  =   "frmEMSS313.frx":0CA5
      ImageCount      =   0
      PrinterProperties=   "frmEMSS313.frx":0D85
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   19
      Top             =   6480
      Width           =   1100
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "รถบริการ"
      Height          =   165
      Left            =   150
      TabIndex        =   35
      Top             =   990
      Width           =   2175
   End
End
Attribute VB_Name = "frmEMSS313"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 14

Private Const CONST_NO = 0
Private Const CONST_DOH_NO = 1
Private Const CONST_EQUIP_NAME = 2
Private Const CONST_EQ_MAKE_NAME = 3
Private Const CONST_EQ_MODEL_NAME = 4
Private Const CONST_REMARK = 5
Private Const CONST_PETROL_DOC_NO_F = 6
Private Const CONST_PETROL_DOC_NO_B = 7
Private Const CONST_CREATE_USER = 8
Private Const CONST_CREATE_DATE = 9
Private Const CONST_UPDATE_USER = 10
Private Const CONST_UPDATE_DATE = 11
Private Const CONST_DOH_ID = 12
Private Const CONST_SERVICE_TYPE = 13

Private mDOH_ID As String
Private mServiceCenter As Long
Private mServiceRemark As String
Private mNotChkServiceCenter As Boolean
Private mNotChangeTextRemark As Boolean
Private mPETROL_DOC_NO_B As String
Private mPETROL_DOC_NO_F As String

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mMode As Enum_ScrMode
Private mRecordCount As Long

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS313"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "การกำหนดรถบริการหล่อลื่น"

Private Sub chkServiceCenter_Click()
On Error GoTo ErrHandle

   If chkServiceCenter.value = 1 Then
      txtServiceCenterRemark.Visible = True
      lblServiceCenterRemark.Visible = True
   Else
      txtServiceCenterRemark.Visible = False
      lblServiceCenterRemark.Visible = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkServiceCenter_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim lngRow As Long

   If MsgBox(GetMsg(Delete_Data_Confirm, "เครื่องจักรกล"), vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   lngRow = grdData.RowIndex(grdData.row)

   If Not DeleteLubricateCar(False) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListLubricateCar Then
      GoTo BEFORE_EXIT
   End If
   
   If mRecordCount > 0 Then
      mMode = Ready
      grdData.row = lngRow
   Else
      mMode = Initial
   End If
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   If cmdDelete.enabled And cmdDelete.Visible Then
      cmdDelete.SetFocus
   End If
   
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function DeleteLubricateCar(pServiceCenter As Boolean) As Boolean
On Error GoTo ErrHandle
   
   Dim strServiceName As String
   Dim strRetMsg As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strID As String

   DeleteLubricateCar = False
   
   strServiceName = "E3_DelLubricateCar"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If pServiceCenter Then
      strID = ""
   Else
      strID = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_ID)
   End If
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteLubricateCar = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteLubricateCar")
   err.Raise gErrhandler.LastErrNo, "DeleteLubricateCar", gErrhandler.LastErrMsg
End Function

Private Sub cmdMachineID_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectDOH Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskMacineCode.enabled Then
      mskMacineCode.SetFocus
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectDOH() As Boolean
On Error GoTo ErrHandle

   Dim strNo As String
   Dim strBudgetEquipType As String
   
   frmEMSS_301.OwnerOrg = True
   frmEMSS_301.LockOrg = True
   If optGov Then
      strBudgetEquipType = gBudgetEquipType.Gov_Code
   Else
      strBudgetEquipType = gBudgetEquipType.NonGov_Code
   End If
   frmEMSS_301.BudgetEquipType = strBudgetEquipType
   frmEMSS_301.show vbModal
   
   If frmEMSS_301.gConfirm Then
   
      mDOH_ID = frmEMSS_301.gDOH_ID
      strNo = frmEMSS_301.gDOH_NO
      If gCurrBudgetEquipType = gBudgetEquipType.Gov_Code Then
         mskMacineCode.Mask = gConstMachineMask8
      Else
         mskMacineCode.Mask = gConstMachineMask9
      End If
      mskMacineCode.Text = strNo
      
      'txtMachineID.Text = frmEMSS_301.gDOH_NO
      'txtMachineBrand.Text = frmEMSS_301.gEQ_MAKE_NAME
      'txtMachineType.Text = frmEMSS_301.gEQ_TYPE_NAME
      'txtMachineRelease.Text = frmEMSS_301.gEQ_MODEL_NAME
      
      If Not GetLubricateCar Then
         GoTo BEFORE_EXIT
      End If
      
   Else
      'mDOH_ID = ""
   End If

BEFORE_EXIT:
   Unload frmEMSS_301
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Function

Private Function GetLubricateCar() As Boolean
On Error GoTo ErrHandle

   GetLubricateCar = False
   
   Dim i As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim lngModelType As Long

   GetLubricateCar = False
   
   strServiceName = "E3_GetLubricateCar"

   lngSin = gSASc.SASDAlloc

   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSASc, lngSin, "DOH_NO", Format_Machine(mskMacineCode.Text, False)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID_OWNER", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If

   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout, , , , "หมายเลขเครื่องจักรกล") Then
      GoTo BEFORE_EXIT
   End If
   
   mDOH_ID = gSASc.SASDGetValue(lngSout, "DOH_ID")
   txtMachineBrand.Text = gSASc.SASDGetValue(lngSout, "EQ_MAKE_NAME")
   txtMachineType.Text = gSASc.SASDGetValue(lngSout, "EQUIP_NAME")
   txtMachineRelease.Text = gSASc.SASDGetValue(lngSout, "EQ_MODEL_NAME")
   
   GetLubricateCar = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "GetLubricateCar")
   err.Raise gErrhandler.LastErrNo, "GetLubricateCar", gErrhandler.LastErrMsg
End Function

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   mMode = Add
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If mRecordCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   Call FillData
   
   Me.enabled = True
   If grdData.enabled Then
      grdData.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   mMode = Edit
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   'Call FillData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim strID As String

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   If mMode = Add Then
      If Not InsertLubricateCar(False) Then
         GoTo BEFORE_EXIT
      End If
      strID = mskMacineCode.Text
   ElseIf mMode = Edit Then
      If Not UpdateLubricateCar(False) Then
         GoTo BEFORE_EXIT
      End If
      strID = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_ID)
   End If
   
   If Not ListLubricateCar Then
      GoTo BEFORE_EXIT
   End If

   Call SetFocusGrid(mMode, strID)

   If mRecordCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If
   Call SetMode(Me, mMode)
   Call SetLocalMode

   Call FillData
   
   Me.enabled = True
   If grdData.enabled Then
      grdData.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function UpdateLubricateCar(pServiceCenter As Boolean) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strID As String
   Dim strRemark As String

   UpdateLubricateCar = False
   
   strServiceName = "E3_UpdLubricateCar"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
      
   If pServiceCenter Then
      strID = ""
      strRemark = Trim$(txtServiceCenterRemark.Text)
   Else
      strID = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_ID)
      strRemark = Trim$(txtRemark.Text)
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", strRemark) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateLubricateCar = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateLubricateCar")
   err.Raise gErrhandler.LastErrNo, "UpdateLubricateCar", gErrhandler.LastErrMsg
End Function

Private Function InsertLubricateCar(pServiceCenter As Boolean) As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim strDohId As String
   Dim strRemark As String

   InsertLubricateCar = False
   
   strServiceName = "E3_InsLubricateCar"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If pServiceCenter Then
      strDohId = ""
      strRemark = Trim$(txtServiceCenterRemark.Text)
   Else
      strDohId = mDOH_ID
      strRemark = Trim$(txtRemark.Text)
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "DOH_ID", strDohId) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "REMARK", strRemark) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   InsertLubricateCar = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertLubricateCar")
   err.Raise gErrhandler.LastErrNo, "InsertLubricateCar", gErrhandler.LastErrMsg
End Function

Private Sub cmdServiceCenterCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ListLubricateCar Then
      GoTo BEFORE_EXIT
   End If
   
   cmdServiceCenterEdit.Visible = True
   cmdServiceCenterSave.Visible = False
   cmdServiceCenterCancel.Visible = False
   
   cmdAdd.Visible = True
   cmdEdit.Visible = True
   cmdDelete.Visible = True
   cmdExit.Visible = True
   
   chkServiceCenter.enabled = False
   txtServiceCenterRemark.Locked = True
   
   mServiceCenter = chkServiceCenter.value
   mServiceRemark = Trim$(txtServiceCenterRemark.Text)
   
   If mRecordCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdServiceCenterCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdServiceCenterEdit_Click()
On Error GoTo ErrHandle

   cmdServiceCenterEdit.Visible = False
   cmdServiceCenterSave.Visible = True
   cmdServiceCenterCancel.Visible = True
   
   cmdAdd.Visible = False
   cmdEdit.Visible = False
   cmdDelete.Visible = False
   cmdExit.Visible = False
   
   chkServiceCenter.enabled = True
   txtServiceCenterRemark.Locked = False
   
   If chkServiceCenter.value = 1 Then
      If _
         (Len(mPETROL_DOC_NO_B) > 0 _
         Or _
         Len(mPETROL_DOC_NO_F) > 0) _
      Then
         chkServiceCenter.enabled = False
      Else
         chkServiceCenter.enabled = True
      End If
   End If
   
   Me.enabled = True
   If chkServiceCenter.enabled Then
      chkServiceCenter.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdServiceCenterEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdServiceCenterSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mServiceCenter = 0 Then
      If Not InsertLubricateCar(True) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If chkServiceCenter.value = 1 Then
         If Not UpdateLubricateCar(True) Then
            GoTo BEFORE_EXIT
         End If
      Else
         If Not DeleteLubricateCar(True) Then
            GoTo BEFORE_EXIT
         End If
         mServiceRemark = ""
         txtServiceCenterRemark.Text = ""
      End If
   End If
   
   cmdServiceCenterEdit.Visible = True
   cmdServiceCenterSave.Visible = False
   cmdServiceCenterCancel.Visible = False
   
   cmdAdd.Visible = True
   cmdEdit.Visible = True
   cmdDelete.Visible = True
   cmdExit.Visible = True
   
   chkServiceCenter.enabled = False
   txtServiceCenterRemark.Locked = True
   
   mServiceCenter = chkServiceCenter.value
   mServiceRemark = Trim$(txtServiceCenterRemark.Text)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdServiceCenterSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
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

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)

   If Not mLock.LockUI Then
      Exit Sub
   End If

   mScreenNo = SCREENNO(MODULE_NAME) & "-P"
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdServiceCenterEdit.tag = "EDIT2"
   
   Call InitForm_Style(Me)
   Call InitGrid
   mskMacineCode.enabled = False
   optGov.Caption = gBudgetEquipType.Gov_Desc
   optNonGov.Caption = gBudgetEquipType.NonGov_Desc
   optNonGov.value = True
   mskMacineCode.Text = gConstMachineFormat9
 
   mMode = Initial
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   If Not ListLubricateCar Then
      GoTo BEFORE_EXIT
   End If
   
   If mRecordCount > 0 Then
      mMode = Ready
      Call SetMode(Me, mMode)
      Call SetLocalMode
   End If
   
   Call FillData

   cmdServiceCenterEdit.Visible = True
   cmdServiceCenterSave.Visible = False
   cmdServiceCenterCancel.Visible = False
   
   chkServiceCenter.enabled = False
   txtServiceCenterRemark.Locked = True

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

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขเครื่องจักรกล", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชนิดของเครื่องจักรกล", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่น", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบรับจ่ายน้ำมันในเงินทุน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบรับจ่ายน้ำมันนอกเงินทุน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 2, jgexAlignCenter)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOH_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "CONST_SERVICE_TYPE", 0, jgexAlignCenter, jgexNoButton, , False)

   m_TotalWidth = 14

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function ListLubricateCar() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData() As String
   Dim strServiceType As String
   Dim lngOrder As Long

   ListLubricateCar = False
   
   strServiceName = "E3_LstLubricateCar"
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", "2") Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   mServiceCenter = 0
   mServiceRemark = ""
   mNotChkServiceCenter = True
   chkServiceCenter.value = 0
   mNotChkServiceCenter = False
   mNotChangeTextRemark = True
   txtServiceCenterRemark.Text = ""
   mNotChangeTextRemark = False
   
   For i = 1 To mRecordCount
   
      lngRow = i - 1
      
      pData(CONST_DOH_NO) = SASDGetValue_Array(gSASc, lngSout, "DOH_NO", lngRow)
      If Len(pData(CONST_DOH_NO)) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
         gCurrBudgetEquipType = gBudgetEquipType.Gov_Code
      Else
         gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
      End If
      
      pData(CONST_EQUIP_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQUIP_NAME", lngRow)
      pData(CONST_EQ_MAKE_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_MAKE_NAME", lngRow)
      pData(CONST_EQ_MODEL_NAME) = SASDGetValue_Array(gSASc, lngSout, "EQ_MODEL_NAME", lngRow)
      pData(CONST_REMARK) = SASDGetValue_Array(gSASc, lngSout, "REMARK", lngRow)
      
      pData(CONST_PETROL_DOC_NO_F) = SASDGetValue_Array(gSASc, lngSout, "PETROL_DOC_NO_F", lngRow)
      pData(CONST_PETROL_DOC_NO_B) = SASDGetValue_Array(gSASc, lngSout, "PETROL_DOC_NO_B", lngRow)
      
      pData(CONST_CREATE_USER) = SASDGetValue_Array(gSASc, lngSout, "CREATE_USER", lngRow)
      pData(CONST_CREATE_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "CREATE_DATETIME", lngRow))
      pData(CONST_UPDATE_USER) = SASDGetValue_Array(gSASc, lngSout, "UPDATE_USER", lngRow)
      pData(CONST_UPDATE_DATE) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "UPDATE_DATETIME", lngRow))
      
      pData(CONST_DOH_ID) = SASDGetValue_Array(gSASc, lngSout, "DOH_ID", lngRow)
      strServiceType = SASDGetValue_Array(gSASc, lngSout, "SERVICE_TYPE", lngRow)
      pData(CONST_SERVICE_TYPE) = strServiceType
      
      If strServiceType = SEVICE_TYPE_CAR_FLAG Then
         lngOrder = lngOrder + 1
         pData(CONST_NO) = lngOrder
         pData(CONST_DOH_NO) = Format_Machine(pData(CONST_DOH_NO), True)
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If
      ElseIf strServiceType = SEVICE_TYPE_CENTER_FLAG Then
         mPETROL_DOC_NO_B = pData(CONST_PETROL_DOC_NO_B)
         mPETROL_DOC_NO_F = pData(CONST_PETROL_DOC_NO_F)
         mServiceCenter = 1
         mNotChkServiceCenter = True
         chkServiceCenter.value = mServiceCenter
         mNotChkServiceCenter = False
         mServiceRemark = pData(CONST_REMARK)
         mNotChangeTextRemark = True
         txtServiceCenterRemark.Text = mServiceRemark
         mNotChangeTextRemark = False
         lblServiceCenterRemark.Visible = True
         txtServiceCenterRemark.Visible = True
      End If
   Next i
   
   mRecordCount = mRecordCount - mServiceCenter
   mCGridEx.Rebind
   
   ListLubricateCar = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListLubricateCar")
   err.Raise gErrhandler.LastErrNo, "ListLubricateCar", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS313 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetFocusGrid(pLastMode As Enum_ScrMode, pID As String)
On Error GoTo ErrHandle

   Dim lngResult As Long

   If pLastMode = Add Then
      lngResult = mCArray.FindItem(CONST_DOH_NO, pID)
   ElseIf pLastMode = Edit Then
      lngResult = mCArray.FindItem(CONST_DOH_ID, pID)
   End If
   
   If lngResult > 0 Then
      grdData.row = lngResult
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
On Error GoTo ErrHandle

   Dim strNo As String

   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   strNo = Replace(mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_NO), "-", "")
   If Len(strNo) = gBudgetEquipType.Gov_DOH_NO_Lenght Then
      mskMacineCode.Mask = gConstMachineMask8
      optGov.value = True
      gCurrBudgetEquipType = gBudgetEquipType.Gov_Code
   Else
      mskMacineCode.Mask = gConstMachineMask9
      optNonGov.value = True
      gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code
   End If
   mskMacineCode.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_NO)
   
   If _
      Len(mCArray.data(grdData.RowIndex(grdData.row), CONST_PETROL_DOC_NO_F)) > 0 _
      Or _
      Len(mCArray.data(grdData.RowIndex(grdData.row), CONST_PETROL_DOC_NO_B)) > 0 _
   Then
      cmdDelete.enabled = False
   Else
      cmdDelete.enabled = cBoolTag(cmdDelete.tag)
   End If
   
   txtMachineType.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_EQUIP_NAME)
   txtMachineBrand.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_EQ_MAKE_NAME)
   txtMachineRelease.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_EQ_MODEL_NAME)
   txtRemark.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_REMARK)
   
   txtCreateDate.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_CREATE_DATE)
   txtCreater.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_CREATE_USER)
   txtUpdateDate.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_UPDATE_DATE)
   txtUpdater.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_UPDATE_USER)
   
   mDOH_ID = mCArray.data(grdData.RowIndex(grdData.row), CONST_DOH_ID)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle

   Select Case mMode
      Case Add
         cmdMachineID.enabled = True
         mskMacineCode.enabled = True
         optGov.enabled = True
         optNonGov.enabled = True
         txtRemark.Locked = False
         cmdServiceCenterEdit.Visible = False
         
         If optGov.value Then
            mskMacineCode.Text = gConstMachineFormat8
         Else
            mskMacineCode.Text = gConstMachineFormat9
         End If
         
         Me.enabled = True
         If mskMacineCode.enabled Then
            mskMacineCode.SetFocus
         End If
            
         txtMachineType.Text = ""
         txtMachineBrand.Text = ""
         txtMachineRelease.Text = ""
         txtRemark.Text = ""
         
         txtCreateDate.Text = ""
         txtCreater.Text = ""
         txtUpdateDate.Text = ""
         txtUpdater.Text = ""
         
      Case Edit
         cmdMachineID.enabled = False
         mskMacineCode.enabled = False
         optGov.enabled = False
         optNonGov.enabled = False
         txtRemark.Locked = False
         cmdServiceCenterEdit.Visible = False
         
         Me.enabled = True
         If txtRemark.enabled Then
            txtRemark.SetFocus
         End If
         
         'txtUpdateDate.Text = ""
         'txtUpdater.Text = ""
         
      Case Initial
         cmdMachineID.enabled = False
         mskMacineCode.enabled = False
         optGov.enabled = False
         optNonGov.enabled = False
         txtRemark.Locked = True
         cmdServiceCenterEdit.Visible = True
         
         If optGov.value Then
            mskMacineCode.Text = gConstMachineFormat8
         Else
            mskMacineCode.Text = gConstMachineFormat9
         End If
         txtMachineType.Text = ""
         txtMachineBrand.Text = ""
         txtMachineRelease.Text = ""
         txtRemark.Text = ""
         
         txtCreateDate.Text = ""
         txtCreater.Text = ""
         txtUpdateDate.Text = ""
         txtUpdater.Text = ""
         
      Case Ready
         cmdMachineID.enabled = False
         mskMacineCode.enabled = False
         optGov.enabled = False
         optNonGov.enabled = False
         txtRemark.Locked = True
         cmdServiceCenterEdit.Visible = True
         
   End Select
   txtRemark.TabStop = Not txtRemark.Locked
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If Len(txtMachineType.Text) = 0 Or Len(mDOH_ID) = 0 Then
      
      If mskMacineCode.Text = gConstMachineFormat8 Or mskMacineCode.Text = gConstMachineFormat9 Then
      
         MsgBox GetMsg(Missing_Data, "หมายเลขเครื่องจักรกล"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If mskMacineCode.enabled = True Then
            mskMacineCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      
      Else
         
         If Not Validate_MskMachine(mskMacineCode, True, "หมายเลขเครื่องจักรกล") Then
            Me.enabled = True
            If mskMacineCode.enabled Then
               'Call SetHighLightMaskEdBox(mskMacineCode)
               mskMacineCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         If Not GetLubricateCar Then
            Me.enabled = True
            If mskMacineCode.enabled Then
               'Call SetHighLightMaskEdBox(mskMacineCode)
               mskMacineCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      End If
   
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub mskMacineCode_Change()
On Error GoTo ErrHandle

   mDOH_ID = ""
   txtMachineBrand.Text = ""
   txtMachineType.Text = ""
   txtMachineRelease.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMacineCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMacineCode_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskMacineCode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskMacineCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskMacineCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii = 13 Then
      If Not Validate_MskMachine(mskMacineCode, True, "หมายเลขเครื่องจักรกล") Then
         Me.enabled = True
         If mskMacineCode.enabled Then
            'Call SetHighLightMaskEdBox(mskMacineCode)
            mskMacineCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      If Not GetLubricateCar Then
         Me.enabled = True
         If mskMacineCode.enabled Then
            'Call SetHighLightMaskEdBox(mskMacineCode)
            mskMacineCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      Me.enabled = True
      If mskMacineCode.enabled Then
         Call SetHighLightMaskEdBox(mskMacineCode)
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskMacineCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optGov_Click()
On Error GoTo ErrHandle

   mskMacineCode.Mask = gConstMachineMask8
   mskMacineCode.enabled = True
   gCurrBudgetEquipType = gBudgetEquipType.Gov_Code

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optGov_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optNonGov_Click()
On Error GoTo ErrHandle

   mskMacineCode.Mask = gConstMachineMask9
   mskMacineCode.enabled = True
   gCurrBudgetEquipType = gBudgetEquipType.NonGov_Code

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optNonGov_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtReMark_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRemark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtServiceCenterRemark_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtServiceCenterRemark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtServiceCenterRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
