VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS175d 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   6705
   ClientLeft      =   615
   ClientTop       =   3375
   ClientWidth     =   9960
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6705
   ScaleWidth      =   9960
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSave2 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   7080
      TabIndex        =   13
      Top             =   6240
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   8520
      TabIndex        =   23
      Top             =   6240
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit2 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   120
      TabIndex        =   12
      Top             =   6240
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel1 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   8520
      TabIndex        =   4
      Top             =   2640
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave1 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   7080
      TabIndex        =   3
      Top             =   2640
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit1 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   90
      TabIndex        =   1
      Top             =   2640
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel2 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   8520
      TabIndex        =   14
      Top             =   6240
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   3165
      Left            =   90
      TabIndex        =   16
      Top             =   3030
      Width           =   9780
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   1470
         Left            =   120
         TabIndex        =   17
         Top             =   1620
         Width           =   9525
         Begin VB.CommandButton cmdCancelDetail 
            Caption         =   "ยกเลิกรายการ"
            Height          =   285
            Left            =   7860
            TabIndex        =   25
            Top             =   975
            Width           =   1380
         End
         Begin VB.CommandButton cmdDelDetail 
            Caption         =   "ลบรายการ"
            Height          =   285
            Left            =   7860
            TabIndex        =   11
            Top             =   975
            Width           =   1380
         End
         Begin VB.CommandButton cmdAddDetail 
            Caption         =   "เพิ่มรายการ"
            Height          =   285
            Left            =   7860
            TabIndex        =   9
            Top             =   270
            Width           =   1380
         End
         Begin VB.CommandButton cmdEqType 
            Caption         =   "..."
            Height          =   300
            Left            =   2355
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   270
            Width           =   345
         End
         Begin VB.ComboBox cboEqSetType 
            Height          =   315
            ItemData        =   "frmEMSS175d.frx":0000
            Left            =   1635
            List            =   "frmEMSS175d.frx":0002
            TabIndex        =   7
            Top             =   630
            Width           =   2040
         End
         Begin EMS.SmartTextBox txtQuantity 
            Height          =   315
            Left            =   4485
            TabIndex        =   8
            Top             =   630
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   0
            MaxLength       =   9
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
         Begin EMS.SmartTextBox txtFrameGrpName 
            Height          =   315
            Left            =   1635
            TabIndex        =   5
            Top             =   270
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   10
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
         Begin EMS.SmartTextBox txtFrameGrpDesc 
            Height          =   315
            Left            =   2745
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   270
            Width           =   2865
            _ExtentX        =   5054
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
         Begin VB.CommandButton cmdSaveDetail 
            Caption         =   "บันทึกรายการ"
            Height          =   285
            Left            =   7860
            TabIndex        =   24
            Top             =   630
            Width           =   1380
         End
         Begin VB.CommandButton cmdEditDetail 
            Caption         =   "แก้ไขรายการ"
            Height          =   285
            Left            =   7860
            TabIndex        =   10
            Top             =   630
            Width           =   1380
         End
         Begin VB.Label lblEqType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสกลุ่มกรอบ"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   585
            TabIndex        =   0
            Top             =   270
            Width           =   975
         End
         Begin VB.Label lblEqSetType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "อัตรากำลัง (เพิ่มเติม)"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   150
            TabIndex        =   20
            Top             =   630
            Width           =   1425
         End
         Begin VB.Label lblQuantity 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3900
            TabIndex        =   19
            Top             =   630
            Width           =   495
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "คัน/เครื่อง"
            Height          =   195
            Left            =   5700
            TabIndex        =   18
            Top             =   630
            Width           =   735
         End
      End
      Begin GridEX20.GridEX GridEx2 
         Height          =   1455
         Left            =   120
         TabIndex        =   22
         Top             =   180
         Width           =   9540
         _ExtentX        =   16828
         _ExtentY        =   2566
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
         FormatStyle(1)  =   "frmEMSS175d.frx":0004
         FormatStyle(2)  =   "frmEMSS175d.frx":0160
         FormatStyle(3)  =   "frmEMSS175d.frx":0210
         FormatStyle(4)  =   "frmEMSS175d.frx":02C4
         FormatStyle(5)  =   "frmEMSS175d.frx":039C
         FormatStyle(6)  =   "frmEMSS175d.frx":0454
         FormatStyle(7)  =   "frmEMSS175d.frx":0534
         ImageCount      =   0
         PrinterProperties=   "frmEMSS175d.frx":0554
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   1560
      TabIndex        =   2
      Top             =   2640
      Width           =   1335
   End
   Begin GridEX20.GridEX GridEx1 
      Height          =   2445
      Left            =   90
      TabIndex        =   15
      Top             =   75
      Width           =   9780
      _ExtentX        =   17251
      _ExtentY        =   4313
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
      FormatStyle(1)  =   "frmEMSS175d.frx":072C
      FormatStyle(2)  =   "frmEMSS175d.frx":0888
      FormatStyle(3)  =   "frmEMSS175d.frx":0938
      FormatStyle(4)  =   "frmEMSS175d.frx":09EC
      FormatStyle(5)  =   "frmEMSS175d.frx":0AC4
      FormatStyle(6)  =   "frmEMSS175d.frx":0B7C
      FormatStyle(7)  =   "frmEMSS175d.frx":0C5C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS175d.frx":0C7C
   End
End
Attribute VB_Name = "frmEMSS175d"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS175d"
Private Const SCREEN_ID = "EMSS175d"
Private Const TITLE_NAME = "บันทึกกรอบอัตรากำลัง"

Private Type TypeMode
   Mode As Enum_ScrMode
End Type

Private iModeHead As TypeMode
Private iModeDetail As TypeMode

Private mGridEX As CGridEX
Private mGridEX2 As CGridEX
Private mArrayPatternFrame As CgrdArray
Private mArray As CgrdArray
Private mArray2 As CgrdArray
Private mArray3 As CgrdArray
Private mArray4 As CgrdArray
Private mClsReport As clsReport
Private mErrCode As Long
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private mEqFrameID As String
Private mEQTypeCode As String
Private mEQTypeName As String

Private mRentGroupCode As String
Private mRentGroupName As String

Private mRowCountComboEqSetType As Long
Private mCountFramePattern As Long

Private mSeqNumberDetail As Long
Private mConstMachineFormat As String
Private mTmpIndexForSaveDetail As String
Private mRowGrid1 As Long
Private mRowGrid2 As Long
Private BUDGET_EQUIP_TYPE As String
Private ENG_ID_FROM As String
Private ENG_ID_TO As String
Private ORG_ID_FROM As String
Private ORG_ID_TO As String

Dim mEqSetType() As String
Dim mFramePattern() As String
Dim mFlagModeAndEdit As Boolean

Dim mDataHeader() As String
Dim mDataHeaderCodeArr() As String
Dim mTmpColumnCount As Long
Dim mColumnDefaultCount As Long
Dim mColumnCount As Long

Dim mModeReport As Boolean

Dim mDataOrgID() As String
Dim mDataPatternID() As String

Private Const CONST_PATTERN_ID = 0
Private Const CONST_PATTERN_EQ_SET_TYPE_CODE = 1
Private Const CONST_PATTERN_QUANTITY = 2
Private Const CONST_PATTERN_COUNT = 3
' *** สำหรับ Get จาก Service ***
Private Const CONST_COL_COUNT_HEAD = 6
Private Const CONST_H_ORG_FULLCODE = 0
Private Const CONST_H_ORG_NAME = 1
Private Const CONST_H_EQ_FRAME_D_ID = 2
Private Const CONST_H_PATTERN_ID = 3
Private Const CONST_H_PATTERN_NAME = 4
Private Const CONST_H_PROJECT_QTY = 5


Private Const CONST_COL_COUNT_DETAIL = 8
Private Const CONST_D_EQ_FRAME_ADD_ID = 0
Private Const CONST_D_EQ_TYPE_CODE = 1
Private Const CONST_D_EQ_TYPE_NAME = 2
Private Const CONST_D_RENT_GROUP_CODE = 3
Private Const CONST_D_RENT_GROUP_NAME = 4
Private Const CONST_D_EQ_SET_TYPE_CODE = 5
Private Const CONST_D_EQ_SET_TYPE_NAME = 6
Private Const CONST_D_QUANTITY = 7

' *** สำหรับ Render Column ***
Private Const CONST_COL_COUNT_TABLE_HEAD = 6
Private Const CONST_HS_SEQ_NUMBER = 0
Private Const CONST_HS_ORG_FULLCODE = 1
Private Const CONST_HS_ORG_NAME = 2
Private Const CONST_HS_PATTERN_NAME = 3
Private Const CONST_HS_PATTERN_DESC = 4
Private Const CONST_HS_PROJECT_QTY = 5

' Tmp เก็บ Data
Private Const CONST_HS_TMP_PATTERN_ID = 6
Private Const CONST_HS_TMP_PATTERN_NAME = 7


Private Const CONST_COL_COUNT_TABLE_DETAIL = 11
Private Const CONST_SD_SEQ_NUMBER = 0
Private Const CONST_SD_EQ_GRP_NAME = 1
Private Const CONST_SD_EQ_GRP_DESC = 2
Private Const CONST_SD_EQ_FRAME_ADD_CNT = 3
Private Const CONST_SD_QUANTITY = 4
Private Const CONST_SD_INDEX_HEAD = 5
Private Const CONST_SD_TMP_EQ_SET_TYPE_CODE = 6
Private Const CONST_SD_TMP_EQ_SET_TYPE_NAME = 7
Private Const CONST_SD_EQ_GRP_ID = 8
Private Const CONST_SD_EQ_FRAME_ADD_ID = 9
Private Const CONST_SD_EQ_FRAME_ID = 10


Private Const CONST_COL_COUNT_HEADER_COLUMN = 2
Private Const CONST_EQ_SET_TYPE_CODE = 0
Private Const CONST_EQ_SET_TYPE_NAME = 1
Private mValue As String
Public frmPreview2 As frmPreview
Private bFlagCanEdit As Boolean
Private mBudgetYear As String
Private mOrderNo As String
Private mCurrentFlag  As String
Private mNoSave As Boolean
Public Property Get NO_SAVE() As Boolean
   NO_SAVE = mNoSave
End Property
Public Property Let CURRENT_FLAG(val As String)
   mCurrentFlag = val
End Property

Public Property Let BUDGET_YEAR(val As String)
   mBudgetYear = val
End Property
Public Property Let ORDER_NO(val As String)
   mOrderNo = val
End Property
Public Property Let CAN_EDIT(val As Boolean)
   bFlagCanEdit = val
End Property
Public Property Let gEQ_FRAME_ID(pdata As String)
   mEqFrameID = pdata
End Property

Public Property Get gMODE_REPORT()
   gMODE_REPORT = mModeReport
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   '  Call ClearField
   cmdPrint.enabled = False
  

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

Private Sub cmdIn_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal

      Unload frm
   Else
      Unload frm
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_id_to_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal

      Unload frm
   Else
      Unload frm
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_id_to_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdEng_id_Click()
On Error GoTo ErrHandle
Dim errCode As Long
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS129
   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   

   iModeDetail.Mode = Add
   Call manageObjectDetail(iModeDetail.Mode)
   Call manageButtonGroupDetail(iModeDetail.Mode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   txtFrameGrpName.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iModeHead.Mode = Ready
   iModeDetail.Mode = Accept 'เป็นอะไรก็ได้
   Call manageObjectHead(iModeHead.Mode)
   Call manageButtonGroupHead(iModeHead.Mode)
   Call manageObjectDetail(iModeDetail.Mode)
   Call manageButtonGroupDetail(iModeDetail.Mode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iModeHead.Mode = Ready
   iModeDetail.Mode = Accept
   Call manageObjectHead(iModeHead.Mode)
   Call manageButtonGroupHead(iModeHead.Mode)
   Call manageObjectDetail(iModeDetail.Mode)
   Call manageButtonGroupDetail(iModeDetail.Mode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mFlagModeAndEdit = False
   
   If iModeDetail.Mode = Add Then
      Call FieldDataDetail
   End If
   
   If GridEx2.ItemCount <= 0 Then
      iModeDetail.Mode = Initial
   Else
      iModeDetail.Mode = Ready
   End If
   
   Call manageObjectDetail(iModeDetail.Mode)
   Call manageButtonGroupDetail(iModeDetail.Mode)
   
   cmdSave2.Visible = True
   cmdSave2.enabled = True
   cmdCancel2.Visible = True
   cmdCancel2.enabled = True
   cmdExit.Visible = False
   cmdExit.enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mArray4.Remove (GridEx2.row)
   mGridEX2.Rebind

   If GridEx2.ItemCount <= 0 Then
      iModeDetail.Mode = Initial
   Else
      iModeDetail.Mode = Ready
   End If
   
   Call manageObjectDetail(iModeDetail.Mode)
   Call manageButtonGroupDetail(iModeDetail.Mode)
   
   cmdSave2.Visible = True
   cmdSave2.enabled = True
   cmdCancel2.Visible = True
   cmdCancel2.enabled = True
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iModeHead.Mode = edit
   iModeDetail.Mode = Accept 'เป็นอะไรก็ได้
   Call manageObjectHead(iModeHead.Mode)
   Call manageButtonGroupHead(iModeHead.Mode)
   Call manageObjectDetail(iModeDetail.Mode)
   Call manageButtonGroupDetail(iModeDetail.Mode)
   mGridEX.Rebind
   GridEx1.row = mRowGrid1
   cmdEdit2.enabled = False
   cmdExit.enabled = False
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iModeHead.Mode = Accept 'เป็นอะไรก็ได้
   If GridEx2.ItemCount > 0 Then
      iModeDetail.Mode = Ready
   Else
      iModeDetail.Mode = Initial
   End If
   
   Call manageObjectHead(iModeHead.Mode)
   Call manageButtonGroupHead(iModeHead.Mode)
   Call manageObjectDetail(iModeDetail.Mode)
   Call manageButtonGroupDetail(iModeDetail.Mode)
   
   cmdExit.Visible = False
   cmdCancel2.Visible = True
   cmdCancel2.enabled = True
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If



   Dim mRowCurrent As Long
   
   If mArray Is Nothing Then GoTo BEFORE_EXIT


   iModeDetail.Mode = edit
   Call manageObjectDetail(iModeDetail.Mode)
   Call manageButtonGroupDetail(iModeDetail.Mode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim tmpmArray As CgrdArray
   Dim frm As frmEMSS175_4
   Set frm = New frmEMSS175_4
   Set tmpmArray = New CgrdArray
   frm.NOT_CHKBOX = True
   frm.gEQ_FRAME_ID = mEqFrameID
   frm.gCOLUMN_COUNT_CODE = mColumnCount
   frm.gCODE_FOR_CHECKBOX = tmpmArray
      
   Load frm
   frm.Show vbModal

   ReDim data(mColumnCount) As String

   If frm.Cancel Then GoTo BEFORE_EXIT

   txtFrameGrpName.Text = frm.gARRAY_RENT_GROUP(1, 2)
   txtFrameGrpDesc.Text = frm.gARRAY_RENT_GROUP(1, 3)
   txtFrameGrpName.tag = frm.gARRAY_RENT_GROUP(1, 4)


   
BEFORE_EXIT:
   Unload frm
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPowerDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS175_3
   Set frm = New frmEMSS175_3
   frm.Show vbModal
   Unload frm
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPowerDetail_Click")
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

   Dim errCode As Long


  Load frmPreviewDialog

   Set mClsReport = New clsRptEMSS183

   Set mClsReport.VSPrinter = frmPreviewDialog.mSVSP
   Call mClsReport.AddParam(mOrderNo, "ORDER_NO")
   Call mClsReport.AddParam(mBudgetYear, "BUDGET_YEAR")
   Call mClsReport.AddParam(mCurrentFlag, "CURRENT_FLAG")
   mClsReport.CGridArrayIndex = 0
   Set mClsReport.CGridArray = mArray3
      
   mClsReport.CGridArrayIndex = 1
   Set mClsReport.CGridArray = mArray
   

    frmPreviewDialog.mSVSP.SaveFile = False
   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   If Not mLock Is Nothing Then mLock.UnlockUI
   frmPreviewDialog.Show vbModal, Me

BEFORE_EXIT:
   Call mArray.init(mColumnCount)
   Call mArray2.init(CONST_COL_COUNT_TABLE_DETAIL)
   Call mArray3.init(CONST_COL_COUNT_HEADER_COLUMN)
   Call mArray4.init(CONST_COL_COUNT_TABLE_DETAIL)

   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
 '  If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'Private Sub cmdPrint_Click()
'On Error GoTo ErrHandle
'Dim mErrCode As Long
'Dim rpt As clsRptEMSS183
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'      Load frmPreview
'      Set rpt = New clsRptEMSS183
'      'Set rpt.VSPrinter = frmPreview.mSVSP
'
'      'Call rpt.AddParam(mEqFrameID, "EQ_FRAME_ID")
'
'      'Public Property Set CGridArray(NewVal As CgrdArray)
'
'''      rpt.CGridArrayIndex = 0
'' '     Set rpt.CGridArray = mArray
'''
''  '    rpt.CGridArrayIndex = 1
''  '    Set rpt.CGridArray = mArray3
'
'      'Set rpt.ARRAY_DATA_TMP = mArray
'      'Set rpt.ARRAY_HEAD_TMP = mArray3
'
'      'Call rpt.AddParam(mArray, "ARRAY_DATA_TMP")
'      'Call rpt.AddParam(mArray3, "ARRAY_HEADER_TMP")
'
'
''      Call rpt.AddParam(gCurrBudgetEquipType, "BUDGET_EQUIP_TYPE")
''      Call rpt.AddParam(txtYear.Text, "BUDGET_YEAR")
''
''      Call rpt.AddParam(Trim$(gUser.Org_Code) & Trim$(gUser.Org_SubCode), "ORG_CODE_FROM")
''      Call rpt.AddParam("", "ORG_CODE_TO")
'
'
''      If Not rpt.Previews(mErrCode) Then
''         GoTo BEFORE_EXIT
''      End If
'
'     Me.Hide
'
'      Call Openform_Child(frmPreview, frmMain.hWnd, True)
'
'      Set frmPreview = Nothing
'      Set rpt = Nothing
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass

'Call LoadData
cmdPrint.enabled = True

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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


Private Sub cmdRentGroup_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS139
   Set frm = New frmEMSS139
   
   frm.EQ_TYPE_CODE = Trim$(txtFrameGrpName.Text)
   frm.gOPTION_STATUS = True
   
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      mRentGroupCode = frm.RENT_GROUP_CODE
      mRentGroupName = frm.RENT_GROUP_NAME
   End If
   
   Unload frm
   
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentGroup_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdSave1_Click()
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String

Dim pOrgID As String
Dim pPatternID As String
Dim pCountDataForInsert As Long

Dim i As Long
Dim j As Long

   If Not mLock.LockUI Then
      Exit Sub
   End If
   j = 0
   pSASD = gSaSc.SASDAlloc

   pCountDataForInsert = 0

   For i = 1 To mArray.ItemCount
      pOrgID = mDataOrgID(i)
      pPatternID = mArray(i, CONST_HS_PATTERN_NAME)
         
      If pPatternID <> "" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_ID", pOrgID, j) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSaSc, pSASD, "PATTERN_ID", pPatternID, j) Then GoTo BEFORE_EXIT
         pCountDataForInsert = pCountDataForInsert + 1
         j = j + 1
      End If
      
   Next i

   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_D_CNT", pCountDataForInsert) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", mEqFrameID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT

      'Call Service
   If Not CallService(gSaSc, "E1_InsEquipFrameD", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check Data Return
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Add Data Complete
   If iModeDetail.Mode = Add Then
      Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)
   Else 'Call Message Show Edit Data Complete
      Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)
   End If

   iModeHead.Mode = Ready
   iModeDetail.Mode = Accept

   Call manageObjectHead(iModeHead.Mode)
   Call manageObjectDetail(iModeDetail.Mode)

   Call manageButtonGroupHead(iModeHead.Mode)
   Call manageButtonGroupDetail(iModeDetail.Mode)

   Call Reset_Page
   mNoSave = False
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave2_Click()
On Error GoTo ErrHandle

Dim pSASD As Long
Dim rcode As Long
Dim sData As String

Dim pOrgID As String
Dim pEqTypeCode As String
Dim pEqTypeName As String
Dim pRentGroupCode As String
Dim pRentGroupName As String
Dim pEqSetTypeCode As String
Dim pEqSetTypeName As String
Dim pQuantity As String
Dim tmpRow As Long

Dim i As Long

   If Not mLock.LockUI Then
      Exit Sub
   End If
   pSASD = gSaSc.SASDAlloc
   
   pOrgID = mDataOrgID(GridEx1.row)
   
   For i = 1 To mArray4.ItemCount
   
      
      pEqSetTypeCode = mArray4.data(i, CONST_SD_TMP_EQ_SET_TYPE_CODE)
      pQuantity = mArray4.data(i, CONST_SD_QUANTITY)

      If Not SASDAddVar_Array(gSaSc, pSASD, "ORG_ID", pOrgID, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_FRAME_GRP_ID", mArray4.data(i, CONST_SD_EQ_GRP_ID), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_SET_TYPE_CODE", pEqSetTypeCode, i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "QUANTITY", pQuantity, i - 1) Then GoTo BEFORE_EXIT
   Next i
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", pOrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ADD_CNT", mArray4.ItemCount) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", mEqFrameID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUserName) Then GoTo BEFORE_EXIT
   
      'Call Service
   If Not CallService(gSaSc, "E1_InsEquipFrameAdd", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check Data Return
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   'Call Message Show Add Data Complete
   If iModeDetail.Mode = Add Then
      Call GetResMsg(0, GetMsg(Add_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)
   Else 'Call Message Show Edit Data Complete
      Call GetResMsg(0, GetMsg(Edit_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)
   End If

   iModeHead.Mode = Ready
   iModeDetail.Mode = Accept
   
   Call manageObjectHead(iModeHead.Mode)
   Call manageObjectDetail(iModeDetail.Mode)
   
   Call manageButtonGroupHead(iModeHead.Mode)
   Call manageButtonGroupDetail(iModeDetail.Mode)
   
   Call Reset_Page
   mNoSave = False

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSaveDetail_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate_Data Then GoTo BEFORE_EXIT

   If Not CheckDupDataInGrid Then
       Call GetResMsg(0, GetMsg(Duplicate_Data, "รหัสกลุ่มกรอบ และ อัตรากำลัง(เพิ่มเติม) "), , vbExclamation, MSG_TITLE_EXCLAMATION)
       GoTo BEFORE_EXIT
   End If

   If iModeDetail.Mode = Add Then
   
      If InsertDetailInGrid Then
         mFlagModeAndEdit = True
         Call ClearField
         
         If GridEx2.ItemCount <= 0 Then
            iModeDetail.Mode = Initial
         Else
            iModeDetail.Mode = Ready
         End If
                  
         Call manageButtonGroupDetail(iModeDetail.Mode)
                  
         cmdEdit2.enabled = False
         cmdSave2.Visible = True
         cmdSave2.enabled = True
         cmdCancel2.Visible = True
         cmdCancel2.enabled = True
         
      End If
   Else 'Edit
      If UpdateDetailInGrid Then
         iModeDetail.Mode = Ready
         Call manageButtonGroupDetail(iModeDetail.Mode)
                  
         cmdEdit2.enabled = False
         cmdSave2.Visible = True
         cmdSave2.enabled = True
         cmdCancel2.Visible = True
         cmdCancel2.enabled = True
      End If
   End If

   Call manageObjectDetail(iModeDetail.Mode)
   Call HilightGrid2
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle

   Validate_Data = False
   
   If Trim$(txtFrameGrpName.Text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblEqType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtFrameGrpName.enabled Then txtFrameGrpName.SetFocus
         GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtFrameGrpDesc.Text) = "" Then
      If Not LoadDataEqGrp(txtFrameGrpName.Text, "") Then
         'Call GetResMsg(0, GetMsg(Invalid_Data, lblEqType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI: If txtFrameGrpName.enabled Then txtFrameGrpName.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If cboEqSetType.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblEqSetType.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cboEqSetType.enabled Then cboEqSetType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtQuantity.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblQuantity.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtQuantity.enabled Then txtQuantity.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Validate_Data = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function


Private Function InsertDetailInGrid() As Boolean
On Error GoTo ErrHandle

Dim pData2() As String

Dim pEqGrpName As String
Dim pEqGrpDesc As String
Dim pRentGroupCode As String
Dim pRentGroupName As String
Dim pEqSetTypeCode As String
Dim pEqSetTypeName As String
Dim pQuantity As String

Dim pTmpCode As String

   InsertDetailInGrid = False

      pEqGrpName = txtFrameGrpName.Text
      pEqGrpDesc = txtFrameGrpDesc.Text
      
      
      
      pTmpCode = mArray3(cboEqSetType.listindex + 1, CONST_EQ_SET_TYPE_CODE)
         
      pEqSetTypeCode = pTmpCode
      
      pEqSetTypeName = cboEqSetType.Text
      pQuantity = txtQuantity.Text
      
      ReDim pData2(CONST_COL_COUNT_TABLE_DETAIL) As String
   
      mSeqNumberDetail = mSeqNumberDetail + 1
   
      pData2(CONST_SD_SEQ_NUMBER) = mSeqNumberDetail
      pData2(CONST_SD_EQ_GRP_NAME) = pEqGrpName
      pData2(CONST_SD_EQ_GRP_DESC) = pEqGrpDesc
      pData2(CONST_SD_EQ_GRP_ID) = txtFrameGrpName.tag
      pData2(CONST_SD_EQ_FRAME_ADD_CNT) = pEqSetTypeName
      pData2(CONST_SD_QUANTITY) = pQuantity
      pData2(CONST_SD_INDEX_HEAD) = mTmpIndexForSaveDetail
      pData2(CONST_SD_TMP_EQ_SET_TYPE_CODE) = pEqSetTypeCode
      pData2(CONST_SD_TMP_EQ_SET_TYPE_NAME) = pEqSetTypeName
           
      mArray4.Add pData2
      
      mGridEX2.Rebind

   InsertDetailInGrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertDetailInGrid")
   Err.Raise gErrhandler.LastErrNo, "InsertDetailInGrid", gErrhandler.LastErrMsg
End Function



Private Function UpdateDetailInGrid() As Boolean
On Error GoTo ErrHandle

Dim pData2() As String

Dim pEqGrpName As String
Dim pEqGrpDesc As String
Dim pRentGroupCode As String
Dim pRentGroupName As String
Dim pRentCode As String
Dim pEqSetTypeCode As String
Dim pEqSetTypeName As String
Dim pQuantity As String

Dim pTmpCode As String

'Dim i As Long

   UpdateDetailInGrid = False

   pEqGrpName = txtFrameGrpName.Text
   pEqGrpDesc = txtFrameGrpDesc.Text
      
   pTmpCode = mArray3(GetListIndexByText(cboEqSetType) + 1, CONST_EQ_SET_TYPE_CODE)
         
   pEqSetTypeCode = pTmpCode
      
   pEqSetTypeName = cboEqSetType.Text
   pQuantity = txtQuantity.Text
      
   mArray4.data(GridEx2.row, CONST_SD_EQ_GRP_NAME) = pEqGrpName
   mArray4.data(GridEx2.row, CONST_SD_EQ_GRP_DESC) = pEqGrpDesc
   mArray4.data(GridEx2.row, CONST_SD_EQ_GRP_ID) = txtFrameGrpName.tag
   mArray4.data(GridEx2.row, CONST_SD_EQ_FRAME_ADD_CNT) = pEqSetTypeName
   mArray4.data(GridEx2.row, CONST_SD_QUANTITY) = pQuantity
   mArray4.data(GridEx2.row, CONST_SD_TMP_EQ_SET_TYPE_CODE) = pEqSetTypeCode
   mArray4.data(GridEx2.row, CONST_SD_TMP_EQ_SET_TYPE_NAME) = pEqSetTypeName
      
   mGridEX2.Rebind

   UpdateDetailInGrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UpdateDetailInGrid")
   Err.Raise gErrhandler.LastErrNo, "UpdateDetailInGrid", gErrhandler.LastErrMsg
End Function


Private Function CheckDupDataInGrid() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim grpName As String
   
   CheckDupDataInGrid = False
     
   grpName = txtFrameGrpName.Text

   For i = 1 To mArray4.ItemCount
      If i = GridEx2.row And iModeDetail.Mode = edit Then GoTo NEXT_LOOP
      
      If grpName = mArray4(i, CONST_SD_EQ_GRP_NAME) And _
         cboEqSetType.Text = mArray4(i, CONST_SD_TMP_EQ_SET_TYPE_NAME) Then
         GoTo BEFORE_EXIT
      End If
NEXT_LOOP:
   Next i
      
   CheckDupDataInGrid = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckDupDataInGrid")
   Err.Raise gErrhandler.LastErrNo, "CheckDupDataInGrid", gErrhandler.LastErrMsg
End Function



Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   Dim monthName As String

   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Set mGridEX2 = New CGridEX
   Set mArray2 = New CgrdArray
   Set mArray3 = New CgrdArray
   Set mArray4 = New CgrdArray
   
   mFlagModeAndEdit = False
   
   Call mArray3.init(CONST_COL_COUNT_HEADER_COLUMN)
   
   Call GetColumnHeader
   
   Call InitCombo
   
   Call initGrid
   Call initGrid2
   
   iModeHead.Mode = Initial
   
   If GetEquipFrameDetail Then
      If RenderData1 Then
         iModeHead.Mode = Ready
         mArray4.Clear
         mSeqNumberDetail = 0
         If RenderData2(0) Then
            Call FieldDataDetail
         End If
      End If
   Else
      cmdEdit1.enabled = False
      cmdEdit2.enabled = False
   End If
   
   manageObjectHead (iModeHead.Mode)
   manageButtonGroupHead (iModeHead.Mode)
   iModeDetail.Mode = Accept
   manageObjectDetail (iModeDetail.Mode)
   manageButtonGroupDetail (iModeDetail.Mode)

   Call HilightGrid1
   mNoSave = True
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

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


Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
            
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
   Next obj
   
   cboEqSetType.Text = ""

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Function GetPatternFrame() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim cls As clsPipeData
Dim RowCount As Long
Dim i As Long
Dim pdata() As String
   pSASD = gSaSc.SASDAlloc
   Set mArrayPatternFrame = New CgrdArray
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", mEqFrameID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_GetPatternFrame", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT
   Call mArrayPatternFrame.init(CONST_PATTERN_COUNT)
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
   
   Set cls = New clsPipeData
   ReDim pdata(CONST_PATTERN_COUNT) As String
   
   
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_PATTERN_COUNT, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(CONST_PATTERN_ID, "PATTERN_ID")
   Call cls.SetValue(CONST_PATTERN_EQ_SET_TYPE_CODE, "EQ_SET_TYPE_CODE")
   Call cls.SetValue(CONST_PATTERN_QUANTITY, "QUANTITY")
   mArrayPatternFrame.Clear
   For i = 0 To RowCount
      pdata(CONST_PATTERN_ID) = cls.GetValue(CONST_PATTERN_ID)
      pdata(CONST_PATTERN_EQ_SET_TYPE_CODE) = cls.GetValue(CONST_PATTERN_EQ_SET_TYPE_CODE)
      pdata(CONST_PATTERN_QUANTITY) = cls.GetValue(CONST_PATTERN_QUANTITY)
      mArrayPatternFrame.Add pdata
   Next i
   GetPatternFrame = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetPatternFrame")
   Err.Raise gErrhandler.LastErrNo, "GetPatternFrame", gErrhandler.LastErrMsg
End Function

Private Function GetEquipFrameDetail() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pCode As String
Dim RowCount As Long
Dim Rowcount2 As Long
Dim RowCount3 As Long
Dim sData As String
Dim sData2 As String
Dim sData3 As String
Dim pdata() As String
Dim pData2() As String
Dim pData3() As String
Dim i As Long
Dim j As Long
Dim k As Long

Dim pOrgID As String
Dim pOrgFullcode As String
Dim pOrgName As String
Dim pEqFrameDID As String
Dim pPatternID As String
Dim pPatternName As String
Dim pProjectQty As String
Dim pTmpRowCountDetail As String
Dim pRowCountDetail As Long
Dim pGrpId As String
Dim pEqFrameAddID As String
Dim pEqFrameID As String
Dim pEqTypeCode As String
Dim pEqTypeName As String
Dim sGrpName As String
Dim sGrpDesc As String
Dim pEqSetTypeCode As String
Dim pEqSetTypeName As String
Dim pQuantity As String

Dim pFlagRenderQuantity As Boolean
Dim pRentCode As String
Dim pTmpQuantity As Long
Dim pDataQuantityTotal() As String

Dim cls As clsPipeData
Dim cls2 As clsPipeData
Dim cls3 As clsPipeData
Dim tmpRow As Long
Dim pTmpOld As String

   If Not GetPatternFrame Then GoTo BEFORE_EXIT
   
   GetEquipFrameDetail = False
   mArray.Clear
   mArray2.Clear
   mArray3.Clear
   mArray4.Clear

   pSASD = gSaSc.SASDAlloc

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", mEqFrameID) Then GoTo BEFORE_EXIT
   'Call Service
   If Not CallService(gSaSc, "E1_GetEquipFrameDetail", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "รายละเอียดกรอบอัตรากำลังเครื่องจักรกล") Then GoTo BEFORE_EXIT

' ********** Get ข้อมูลชุดเครื่องจักรกล (สำหรับแสดงส่วนของ header ในตาราง)**********
   sData3 = SASDGetValue(gSaSc, rcode, "ROW_COUNT_3")
   RowCount3 = val(sData3)
   mRowCountComboEqSetType = RowCount3

   Set cls3 = New clsPipeData
   If Not cls3.init(gSaSc, ColumnPipe, RowCount3, CONST_COL_COUNT_HEADER_COLUMN, rcode) Then GoTo BEFORE_EXIT
   
   Call cls3.SetValue(CONST_EQ_SET_TYPE_CODE, "EQ_CODE")
   Call cls3.SetValue(CONST_EQ_SET_TYPE_NAME, "EQ_NAME")
   
   If RowCount3 < 1 Then GoTo BEFORE_EXIT
   
   ReDim pData3(CONST_COL_COUNT_HEADER_COLUMN - 1) As String

   For i = 1 To RowCount3
      pData3(CONST_EQ_SET_TYPE_CODE) = cls3.GetValue(CONST_EQ_SET_TYPE_CODE)
      pData3(CONST_EQ_SET_TYPE_NAME) = cls3.GetValue(CONST_EQ_SET_TYPE_NAME)
      mArray3.Add pData3
   Next i

   
' ********** Get ข้อมูลรายละเอียดอัตรากำลังแต่ละหน่วยงาน **********
' ********** Table Top **********
   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT_HEAD")
   
   RowCount = val(sData)
   
   ReDim mDataOrgID(RowCount) As String
   ReDim mDataPatternID(RowCount) As String
   
   Set cls = New clsPipeData
   
   'ReDim pData(mColumnCount) As String
   ReDim pdata(val(CONST_COL_COUNT_TABLE_HEAD) + RowCount3) As String
   
   
   If Not cls.init(gSaSc, RowPipe, RowCount, mColumnCount + 1, rcode) Then GoTo BEFORE_EXIT
   For i = 0 To RowCount - 1
      pFlagRenderQuantity = False
   
     Call cls.SetValue(i, "REC")
      
      pOrgID = cls.GetValue(i)
      pOrgFullcode = cls.GetValue(i)
      pOrgName = cls.GetValue(i)
      pEqFrameDID = cls.GetValue(i)
      pPatternID = cls.GetValue(i)
      pPatternName = cls.GetValue(i)
      pProjectQty = cls.GetValue(i)
      pTmpRowCountDetail = SASDGetValue_Array(gSaSc, rcode, "D_RC", i)
      pRowCountDetail = val(pTmpRowCountDetail)
        
      pdata(CONST_HS_SEQ_NUMBER) = i + 1
      pdata(CONST_HS_ORG_FULLCODE) = Format_OrgAddress(pOrgFullcode)
      pdata(CONST_HS_ORG_NAME) = pOrgName
      pdata(CONST_HS_PATTERN_NAME) = pPatternID
      pdata(CONST_HS_PROJECT_QTY) = pProjectQty
      pdata(CONST_HS_PATTERN_DESC) = pPatternName
      For k = 1 To RowCount3
         pdata(CONST_COL_COUNT_TABLE_HEAD + k) = ""
      Next k
      
      pdata(CONST_HS_TMP_PATTERN_ID) = ""
      pdata(CONST_HS_TMP_PATTERN_NAME) = ""
        
      ' เก็บ PATTERN_ID
      mDataPatternID(i + 1) = pPatternID
        
      ' เก็บ ORG_ID
      mDataOrgID(i + 1) = pOrgID
      If pPatternID <> "" Then
         For k = 1 To RowCount3
            pdata((k - 1) + CONST_COL_COUNT_TABLE_HEAD) = GetQuantity(pPatternID, mArray3(k, CONST_EQ_SET_TYPE_CODE), mRowCountComboEqSetType)
         Next k
      End If
      
       Set cls2 = New clsPipeData
         
       Call cls2.init(gSaSc, RowPipe, pRowCountDetail, CONST_COL_COUNT_DETAIL, rcode)
       pTmpQuantity = 0
       
      ReDim pDataQuantityTotal(RowCount3) As String
    
      For j = 0 To pRowCountDetail - 1
         ReDim pData2(CONST_COL_COUNT_TABLE_DETAIL) As String
         Dim pXXX As String
      
         pXXX = "REC" & "[" & i & "]"
         Call cls2.SetValue(j, pXXX)


         pEqFrameAddID = cls2.GetValue(j)
         pEqFrameID = cls2.GetValue(j)
         sGrpName = cls2.GetValue(j)
         sGrpDesc = cls2.GetValue(j)
         pEqSetTypeCode = cls2.GetValue(j)
         pEqSetTypeName = cls2.GetValue(j)
         pQuantity = cls2.GetValue(j)
         pGrpId = cls2.GetValue(j)
         pData2(CONST_SD_SEQ_NUMBER) = j + 1
         pData2(CONST_SD_EQ_FRAME_ADD_ID) = pEqFrameAddID
         pData2(CONST_SD_EQ_FRAME_ID) = pEqFrameID
         pData2(CONST_SD_EQ_GRP_DESC) = sGrpDesc
         pData2(CONST_SD_EQ_GRP_NAME) = sGrpName
         pData2(CONST_SD_EQ_GRP_ID) = pGrpId
         pData2(CONST_SD_EQ_FRAME_ADD_CNT) = pEqSetTypeName
         pData2(CONST_SD_QUANTITY) = pQuantity
         pData2(CONST_SD_INDEX_HEAD) = i
         pData2(CONST_SD_TMP_EQ_SET_TYPE_CODE) = pEqSetTypeCode
         pData2(CONST_SD_TMP_EQ_SET_TYPE_NAME) = pEqSetTypeName
      
         For k = 1 To RowCount3
            If pEqSetTypeCode = mArray3(k, 0) Then
               If pTmpOld <> pEqSetTypeCode Then
                  pTmpQuantity = 0
                  pTmpOld = pEqSetTypeCode
               End If
               pTmpQuantity = pTmpQuantity + val(pQuantity)
               pDataQuantityTotal(k) = pTmpQuantity
               pFlagRenderQuantity = True
            End If
         Next k
         
         mArray2.Add pData2
      
      Next j
   
      If pFlagRenderQuantity Then
         For k = 1 To RowCount3
            pdata((k - 1) + CONST_COL_COUNT_TABLE_HEAD) = val(pDataQuantityTotal(k)) + val(pdata((k - 1) + CONST_COL_COUNT_TABLE_HEAD))
         Next k
      End If
      pFlagRenderQuantity = False
      mArray.Add pdata
   Next i
   
   
    GetEquipFrameDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetEquipFrameDetail")
   Err.Raise gErrhandler.LastErrNo, "GetEquipFrameDetail", gErrhandler.LastErrMsg
End Function
Private Function GetQuantity(patternId As String, eqSetTypeCode As String, eqSetTypeCodeCount As Long) As Long
On Error GoTo ErrHandle
   Dim i As Long
   Dim j As Long
   i = 1
   GetQuantity = 0
   If eqSetTypeCodeCount = 0 Then GoTo BEFORE_EXIT
   While (i < mArrayPatternFrame.ItemCount)
      If patternId <> mArrayPatternFrame(i, CONST_PATTERN_ID) Then GoTo NEXT_LOOP
      For j = 0 To eqSetTypeCodeCount - 1
         If eqSetTypeCode = mArrayPatternFrame(i + j, CONST_PATTERN_EQ_SET_TYPE_CODE) Then
            GetQuantity = val(mArrayPatternFrame(i + j, CONST_PATTERN_QUANTITY))
            GoTo BEFORE_EXIT
         End If
      Next j
NEXT_LOOP:
      i = i + mRowCountComboEqSetType
   Wend
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetQuantity")
   Err.Raise gErrhandler.LastErrNo, "GetQuantity", gErrhandler.LastErrMsg
End Function
Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim mHeaderDesc As String
Dim m_TotalWidth As Long
Dim i As Long

Dim cellColor1 As JSFormatStyle

Dim pColumnDefaultCount As Long
Dim pColumnHeaderCount As Long
Dim pTotalColumn As Long

Dim pTmp1 As String
Dim pTmp2 As String
Dim pTmp3 As String

Call Grid_Init_Default(GridEx1, False, True, True)

Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล", 1, jgexAlignCenter)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 1, jgexAlignLeft)
'Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditDropDown, "รูปแบบอัตรากำลัง", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รูปแบบอัตรากำลัง", 3, jgexAlignLeft)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "NAME", 3, jgexAlignLeft, , , False)
Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนหมวด", 1, jgexAlignRight)


If mTmpColumnCount > 0 Then
   For i = 1 To mTmpColumnCount
      mHeaderDesc = mArray3(i, 1)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, mHeaderDesc, 1, jgexAlignRight)
   Next
End If

m_TotalWidth = 9

Call CrateGrid(GridEx1, m_GXColumns, m_TotalWidth, 350)

GridEx1.Columns(CONST_HS_PATTERN_NAME + 1).HasValueList = True
GridEx1.Columns(CONST_HS_PATTERN_NAME + 1).ValueList.Add "", ""
For i = 0 To mCountFramePattern - 1
   pTmp1 = mFramePattern(i, 0)
   pTmp2 = mFramePattern(i, 1)
   pTmp3 = mFramePattern(i, 2)
   GridEx1.Columns(CONST_HS_PATTERN_NAME + 1).ValueList.Add pTmp1, pTmp2
Next i


Set mGridEX = New CGridEX
Set mArray = New CgrdArray



Set cellColor1 = GridEx1.FormatStyles.Add("ColumnCells")
cellColor1.BackColor = RGB(255, 0, 0)

pColumnDefaultCount = val(CONST_COL_COUNT_TABLE_HEAD)
mColumnDefaultCount = pColumnDefaultCount
pColumnHeaderCount = mTmpColumnCount

pTotalColumn = pColumnDefaultCount + pColumnHeaderCount

mColumnCount = pTotalColumn 'ใส่ จำนวน Column ทั้งหมดเพื่อ Render ตอนมี Data

Call mArray.init(mColumnCount)
Call mGridEX.InitObject(GridEx1, mArray, , False)
GridEx1.Columns(1).Width = 600
GridEx1.Columns(2).Width = 1350
GridEx1.Columns(3).Width = 2900
GridEx1.Columns(4).Width = 1600
GridEx1.Columns(5).Width = 1100


If mTmpColumnCount > 0 Then
   mTmpColumnCount = mTmpColumnCount + pColumnDefaultCount
   For i = 5 To mTmpColumnCount
      GridEx1.Columns(i).Width = 1300
      GridEx1.Columns(i).EditType = jgexEditNone
   Next
End If

mGridEX.AutoSortColumn = False
mGridEX.NotColumnResize = False
GridEx1.AllowEdit = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub initGrid2()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

Call Grid_Init_Default(GridEx2, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มกรอบ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มกรอบอัตรากำลัง", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อัตรากำลัง (เพิ่มเติม)", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน (คัน / เครื่อง)", 1, jgexAlignRight)
   
   m_TotalWidth = 5
   
   Call CrateGrid(GridEx2, m_GXColumns, m_TotalWidth, 350)
   Call mArray2.init(CONST_COL_COUNT_TABLE_DETAIL)
   Call mArray4.init(CONST_COL_COUNT_TABLE_DETAIL)
   Call mGridEX2.InitObject(GridEx2, mArray4, , False)
   
   GridEx2.Columns(1).Width = 585
   GridEx2.Columns(2).Width = 1395
   GridEx2.Columns(3).Width = 3450
   GridEx2.Columns(4).Width = 2220
   GridEx2.Columns(5).Width = 1590
   
   
   mGridEX2.AutoSortColumn = False
   mGridEX2.NotColumnResize = False
   GridEx2.AllowEdit = False


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub InitCombo()
On Error GoTo ErrHandle

   If Not LoadDataCboEquipSetType(cboEqSetType, mEqSetType(), True) Then GoTo BEFORE_EXIT
   If Not LoadDataCboFramePatternNotCombo(mFramePattern(), mEqFrameID, True, mCountFramePattern) Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   Err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub


Private Function GetColumnHeader() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pCode As String
Dim pdata() As String
Dim sDOC_NO As String, sDoc_no_like As String
Dim sDOH_ID As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sFormat As String
Dim sFlagCurrent As String
Dim sFlagCurrentTmp As String
Dim pDataReturn() As String
Dim lngRowCount As Long, lngColCount As Long

Dim RowCount As Long

Dim cls As clsPipeData
Dim i As Long

   GetColumnHeader = False
   

   mArray3.Clear
   pSASD = gSaSc.SASDAlloc
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", ACTIVE_CODE) Then GoTo BEFORE_EXIT

   ' Call Service
   If Not CallService(gSaSc, "E1_LstEquipSetType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Load_Data_Fail) Then GoTo BEFORE_EXIT

   pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "ชุดเครื่องจักรกล") Then GoTo BEFORE_EXIT

   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   RowCount = val(sData)

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, RowCount, CONST_COL_COUNT_HEADER_COLUMN, rcode) Then GoTo BEFORE_EXIT

   Call cls.SetValue(CONST_EQ_SET_TYPE_CODE, "EQ_SET_TYPE_CODE")
   Call cls.SetValue(CONST_EQ_SET_TYPE_NAME, "EQ_SET_TYPE_NAME")

   If RowCount < 1 Then GoTo BEFORE_EXIT

   ReDim mDataHeader(CONST_COL_COUNT_HEADER_COLUMN - 1) As String
   ReDim mDataHeaderCodeArr(RowCount) As String

   mTmpColumnCount = RowCount

   For i = 1 To RowCount
      mDataHeader(CONST_EQ_SET_TYPE_CODE) = cls.GetValue(CONST_EQ_SET_TYPE_CODE)
      mDataHeader(CONST_EQ_SET_TYPE_NAME) = cls.GetValue(CONST_EQ_SET_TYPE_NAME)
      mDataHeaderCodeArr(i) = mDataHeader(CONST_EQ_SET_TYPE_CODE)
      mArray3.Add mDataHeader
   Next i

   GetColumnHeader = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetColumnHeader")
   Err.Raise gErrhandler.LastErrNo, "GetColumnHeader", gErrhandler.LastErrMsg
End Function


Private Function LoadDataEqGrp(ByRef sGrpName As String, sName As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sType As String
Dim cls As clsPipeData
Dim i As Long
Dim sID As String
Dim sDesc As String
LoadDataEqGrp = False
   

  
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", mEqFrameID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_GRP_NAME", sGrpName) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_LstFrameGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "กรอบอัตรากำลังเครื่องจักรกล") Then GoTo BEFORE_EXIT



   sData = SASDGetValue(gSaSc, rcode, "ROW_COUNT")
   
   RowCount = val(sData)
   
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, RowPipe, RowCount, 5, rcode) Then GoTo BEFORE_EXIT

   
   
   If RowCount < 1 Then GoTo BEFORE_EXIT
      
   For i = 0 To RowCount - 1
      Call cls.SetValue(i, "RECORD")
      sID = cls.GetValue(i)
      sName = cls.GetValue(i)
      sDesc = cls.GetValue(i)
   Next i
   
   txtFrameGrpName.Text = sName
   txtFrameGrpName.tag = sID
   txtFrameGrpDesc.Text = sDesc
   LoadDataEqGrp = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEqGrp")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEqGrp", gErrhandler.LastErrMsg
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

Private Function RenderData1() As Boolean
On Error GoTo ErrHandle
   Dim pPatternID As String
   Dim pTmpPatternID As String
   Dim pPatternName As String
   Dim i As Long
   Dim j As Long

    RenderData1 = False
    
    mGridEX.Rebind
   
    RenderData1 = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderData1")
   Err.Raise gErrhandler.LastErrNo, "RenderData1", gErrhandler.LastErrMsg
End Function


Private Function RenderData2(ByVal pIndex As Long) As Boolean
On Error GoTo ErrHandle

   Dim pdata() As String
   Dim pSeqNumber As String
   Dim pRentCode As String
   Dim pRentGroupName As String
   Dim pEqFrameAddCnt As String
   Dim pQuantity As String
   Dim pIndexHead As String
   Dim pTmpEqTypeCode As String
   Dim pTmpEqTypeName As String
   Dim pTmpRentGroupCode As String
   Dim pTmpEqSetTypeCode As String
   Dim pTmpEqSetTypeName As String
   
   Dim pTmpNum As Long
   Dim i  As Long
   
   Dim pFlagManageMode As Boolean

   RenderData2 = False
   pFlagManageMode = False
     

    
   i = pIndex
   For i = 1 To mArray2.ItemCount
      If pIndex - 1 <> mArray2(i, CONST_SD_INDEX_HEAD) Then GoTo NEXT_LOOP
      ReDim pdata(CONST_COL_COUNT_TABLE_DETAIL) As String
      pSeqNumber = mArray2(i, CONST_SD_SEQ_NUMBER)
      pRentCode = mArray2(i, CONST_SD_EQ_GRP_NAME)
      pRentGroupName = mArray2(i, CONST_SD_EQ_GRP_DESC)
      pEqFrameAddCnt = mArray2(i, CONST_SD_EQ_FRAME_ADD_CNT)
      pQuantity = mArray2(i, CONST_SD_QUANTITY)
      pIndexHead = mArray2(i, CONST_SD_INDEX_HEAD)
      pTmpEqSetTypeCode = mArray2(i, CONST_SD_TMP_EQ_SET_TYPE_CODE)
      pTmpEqSetTypeName = mArray2(i, CONST_SD_TMP_EQ_SET_TYPE_NAME)
      
      
      pTmpNum = val(pIndexHead)
      
      pdata(CONST_HS_SEQ_NUMBER) = pSeqNumber
      pdata(CONST_SD_EQ_GRP_NAME) = pRentCode
      pdata(CONST_SD_EQ_GRP_DESC) = pRentGroupName
      pdata(CONST_SD_EQ_GRP_ID) = mArray2(i, CONST_SD_EQ_GRP_ID)
      pdata(CONST_SD_EQ_FRAME_ADD_CNT) = pEqFrameAddCnt
      pdata(CONST_SD_QUANTITY) = pQuantity
      pdata(CONST_SD_INDEX_HEAD) = pIndexHead
      pdata(CONST_SD_TMP_EQ_SET_TYPE_CODE) = pTmpEqSetTypeCode
      pdata(CONST_SD_TMP_EQ_SET_TYPE_NAME) = pTmpEqSetTypeName
      
      mSeqNumberDetail = mSeqNumberDetail + 1
      
      mArray4.Add pdata
      pFlagManageMode = True
      mTmpIndexForSaveDetail = pIndexHead
NEXT_LOOP:
   Next i
   If pFlagManageMode Then

   Else
     pIndexHead = GridEx1.row
     mTmpIndexForSaveDetail = pIndexHead
   End If
   
   RenderData2 = True
BEFORE_EXIT:
   mGridEX2.Rebind
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderData2")
   Err.Raise gErrhandler.LastErrNo, "RenderData2", gErrhandler.LastErrMsg
End Function


Private Sub manageObjectHead(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim i As Long

   mRowGrid1 = GridEx1.row
   If sMode = edit Then
      GridEx1.enabled = True
      GridEx1.Columns(CONST_HS_PATTERN_NAME + 1).EditType = jgexEditDropDown
      mGridEX.Prompt_Add CONST_HS_PATTERN_NAME + 1
     
      For i = CONST_HS_PATTERN_NAME + 2 To mTmpColumnCount
         GridEx1.Columns(i).CellStyle = GridEx1.FormatStyles(4).Name
      Next i
   ElseIf sMode = Initial Then
      GridEx1.enabled = False
      GridEx1.Columns(CONST_HS_PATTERN_NAME + 1).EditType = jgexEditNone
      mGridEX.Prompt_Clear
  
   ElseIf sMode = Ready Then
      GridEx1.enabled = True
      GridEx1.Columns(CONST_HS_PATTERN_NAME + 1).EditType = jgexEditNone
      mGridEX.Prompt_Clear
   
   Else
      GridEx1.enabled = False
   End If

   If sMode <> edit Then
      For i = CONST_HS_PATTERN_NAME + 2 To mTmpColumnCount
         GridEx1.Columns(i).CellStyle = GridEx1.FormatStyles(1).Name
      Next i
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageObjectHead")
   Err.Raise gErrhandler.LastErrNo, "manageObjectHead", gErrhandler.LastErrMsg
End Sub


Private Sub manageObjectDetail(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim i As Long

If sMode = Add Then
   GridEx2.enabled = False

   txtFrameGrpName.enabled = True
   txtFrameGrpDesc.enabled = True
   cmdEqType.enabled = True
   cboEqSetType.enabled = True
   txtQuantity.enabled = True

ElseIf sMode = edit Then
   GridEx2.enabled = False

   txtFrameGrpName.enabled = True
   txtFrameGrpDesc.enabled = True
   cmdEqType.enabled = True
   cboEqSetType.enabled = True
   txtQuantity.enabled = True

ElseIf sMode = Initial Then
   GridEx2.enabled = False

   txtFrameGrpName.enabled = False
   txtFrameGrpDesc.enabled = False
   cmdEqType.enabled = False
   cboEqSetType.enabled = False
   txtQuantity.enabled = False


ElseIf sMode = Ready Then
   GridEx2.enabled = True

   txtFrameGrpName.enabled = False
   txtFrameGrpDesc.enabled = False
   cmdEqType.enabled = False
   cboEqSetType.enabled = False
   txtQuantity.enabled = False

Else
   GridEx2.enabled = False

   txtFrameGrpName.enabled = False
   txtFrameGrpDesc.enabled = False
   cmdEqType.enabled = False
   cboEqSetType.enabled = False
   txtQuantity.enabled = False

End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageObjectHead")
   Err.Raise gErrhandler.LastErrNo, "manageObjectHead", gErrhandler.LastErrMsg
End Sub



Private Sub manageButtonGroupHead(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle

If sMode = edit Then
   cmdEdit1.Visible = True
   cmdEdit1.enabled = False
   cmdPrint.Visible = False
   cmdPrint.enabled = False
   cmdSave1.Visible = True
   cmdSave1.enabled = True
   cmdCancel1.Visible = True
   cmdCancel1.enabled = True
   
ElseIf sMode = Initial Then
   cmdEdit1.Visible = True
   cmdEdit1.enabled = True And bFlagCanEdit
   cmdPrint.Visible = False
   cmdPrint.enabled = False
   cmdSave1.Visible = False
   cmdSave1.enabled = False
   cmdCancel1.Visible = False
   cmdCancel1.enabled = False

ElseIf sMode = Ready Then
   cmdEdit1.Visible = True
   cmdEdit1.enabled = True And bFlagCanEdit
   cmdPrint.Visible = True
   cmdPrint.enabled = True
   cmdSave1.Visible = False
   cmdSave1.enabled = False
   cmdCancel1.Visible = False
   cmdCancel1.enabled = False

Else 'Mode Enable = False
   cmdEdit1.enabled = False
   cmdPrint.enabled = False
   cmdSave1.enabled = False
   cmdCancel1.enabled = False
   
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButtonGroupHead")
   Err.Raise gErrhandler.LastErrNo, "manageButtonGroupHead", gErrhandler.LastErrMsg
End Sub


Private Sub manageButtonGroupDetail(ByVal sMode As Enum_ScrMode)
On Error GoTo ErrHandle

If sMode = Add Then
   cmdAddDetail.Visible = True
   cmdAddDetail.enabled = False
   cmdEditDetail.Visible = False
   cmdEditDetail.enabled = False
   cmdDelDetail.Visible = False
   cmdDelDetail.enabled = False
   cmdSaveDetail.Visible = True
   cmdSaveDetail.enabled = True
   cmdCancelDetail.Visible = True
   cmdCancelDetail.enabled = True

   cmdEdit2.Visible = True
   cmdEdit2.enabled = False
   cmdSave2.Visible = True
   cmdSave2.enabled = False
   cmdCancel2.Visible = True
   cmdCancel2.enabled = False
   cmdExit.Visible = True
   cmdExit.enabled = False


ElseIf sMode = edit Then
   cmdAddDetail.Visible = False
   cmdAddDetail.enabled = False
   cmdEditDetail.Visible = True
   cmdEditDetail.enabled = False
   cmdDelDetail.Visible = False
   cmdDelDetail.enabled = False
   cmdSaveDetail.Visible = True
   cmdSaveDetail.enabled = True
   cmdCancelDetail.Visible = True
   cmdCancelDetail.enabled = True

   cmdEdit2.Visible = True
   cmdEdit2.enabled = False
   cmdSave2.Visible = True
   cmdSave2.enabled = False
   cmdCancel2.Visible = True
   cmdCancel2.enabled = False
   cmdExit.Visible = True
   cmdExit.enabled = False
   cmdEditDetail.Top = cmdAddDetail.Top
ElseIf sMode = Initial Then
   cmdAddDetail.Visible = True
   cmdAddDetail.enabled = True
   cmdEditDetail.Visible = False
   cmdEditDetail.enabled = False
   cmdDelDetail.Visible = False
   cmdDelDetail.enabled = False
   cmdSaveDetail.Visible = False
   cmdSaveDetail.enabled = False
   cmdCancelDetail.Visible = False
   cmdCancelDetail.enabled = False

   cmdEdit2.Visible = True
   cmdEdit2.enabled = False
   cmdSave2.Visible = True
   cmdSave2.enabled = False
   cmdCancel2.Visible = True
   cmdCancel2.enabled = False
   cmdExit.Visible = True
   cmdExit.enabled = True
   cmdEditDetail.Top = cmdSaveDetail.Top
ElseIf sMode = Ready Then
   cmdAddDetail.Visible = True
   cmdAddDetail.enabled = True
   cmdEditDetail.Visible = True
   cmdEditDetail.enabled = True
   cmdDelDetail.Visible = True
   cmdDelDetail.enabled = True
   cmdSaveDetail.Visible = False
   cmdSaveDetail.enabled = False
   cmdCancelDetail.Visible = False
   cmdCancelDetail.enabled = False

   cmdEditDetail.Top = cmdSaveDetail.Top
   
   cmdEdit2.Visible = True
   cmdEdit2.enabled = False
   cmdSave2.Visible = True
   cmdSave2.enabled = True
   cmdCancel2.Visible = True
   cmdCancel2.enabled = False
   cmdExit.Visible = True
   cmdExit.enabled = True

Else 'Mode Enable = False
   'cmdAddDetail.Visible = False
   cmdAddDetail.enabled = False
   'cmdEditDetail.Visible = False
   cmdEditDetail.enabled = False
   'cmdDelDetail.Visible = False
   cmdDelDetail.enabled = False
   'cmdSaveDetail.Visible = False
   cmdSaveDetail.enabled = False
   'cmdCancelDetail.Visible = False
   cmdCancelDetail.enabled = False

   cmdEdit2.Visible = True
   cmdEdit2.enabled = True And bFlagCanEdit
   cmdSave2.Visible = False
   cmdSave2.enabled = False
   cmdCancel2.Visible = True
   cmdCancel2.enabled = False
   cmdExit.Visible = True
   cmdExit.enabled = True

End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "manageButtonGroupDetail")
   Err.Raise gErrhandler.LastErrNo, "manageButtonGroupDetail", gErrhandler.LastErrMsg
End Sub


Private Function FieldDataDetail() As Boolean
On Error GoTo ErrHandle
Dim pEqSetTypeCode As String
Dim pTmpCode As String
Dim i As Long

   FieldDataDetail = False

   txtFrameGrpName.Text = mArray4(GridEx2.row, CONST_SD_EQ_GRP_NAME)
   txtFrameGrpDesc.Text = mArray4(GridEx2.row, CONST_SD_EQ_GRP_DESC)
   txtFrameGrpName.tag = mArray4(GridEx2.row, CONST_SD_EQ_GRP_ID)
   
   pEqSetTypeCode = mArray4(GridEx2.row, CONST_SD_TMP_EQ_SET_TYPE_CODE)
   
   
   If pEqSetTypeCode <> "" Then
      For i = 0 To mRowCountComboEqSetType
         pTmpCode = mEqSetType(i, 0)
         
         If pEqSetTypeCode = pTmpCode Then
            cboEqSetType.listindex = i
            Exit For
         End If
         
      Next i
      
   Else
      cboEqSetType.listindex = 0
      cboEqSetType.Text = ""
   End If
   
   txtQuantity.Text = mArray4(GridEx2.row, CONST_SD_QUANTITY)
   
    FieldDataDetail = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FieldDataDetail")
   Err.Raise gErrhandler.LastErrNo, "FieldDataDetail", gErrhandler.LastErrMsg
End Function
Private Sub HilightGrid1()
On Error GoTo ErrHandle
   Dim mRowCurrent As Long
   If mArray Is Nothing Then GoTo BEFORE_EXIT
   If mArray.ItemCount <= 0 Then GoTo BEFORE_EXIT

   mRowCurrent = GridEx1.row
   mArray4.Clear
   mSeqNumberDetail = 0
   Call RenderData2(mRowCurrent)
   Call FieldDataDetail
   If mArray4.ItemCount > 0 Then GridEx2.enabled = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HilightGrid1")
   Err.Raise gErrhandler.LastErrNo, "HilightGrid1", gErrhandler.LastErrMsg
End Sub

Private Sub GridEx1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   
   Call HilightGrid1
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEx1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Reset_Page()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim i As Integer
   Dim pTmpRowInGrid As Long
   

   iModeHead.Mode = Initial
   
   If GridEx1.ItemCount > 0 Then
      pTmpRowInGrid = GridEx1.row
   End If
   
   If GetEquipFrameDetail Then
      If RenderData1 Then
         iModeHead.Mode = Ready
         mArray4.Clear
         mSeqNumberDetail = 0
         If RenderData2(GridEx1.row) Then
            Call FieldDataDetail
            If GridEx1.ItemCount > 0 Then
               GridEx1.row = pTmpRowInGrid
            End If
         End If
      End If
   End If
   
   manageObjectHead (iModeHead.Mode)
   manageButtonGroupHead (iModeHead.Mode)
   iModeDetail.Mode = Accept
   manageObjectDetail (iModeDetail.Mode)
   manageButtonGroupDetail (iModeDetail.Mode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Reset_Page")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function HilightGrid2()
On Error GoTo ErrHandle
Dim row As Long
Dim pTmpCode As String
   If mArray4.ItemCount <= 0 Then GoTo BEFORE_EXIT
   row = GridEx2.row
   
   txtFrameGrpName.Text = mArray4(row, CONST_SD_EQ_GRP_NAME)
   txtFrameGrpDesc.Text = mArray4(row, CONST_SD_EQ_GRP_DESC)
   cboEqSetType.Text = mArray4(row, CONST_SD_EQ_FRAME_ADD_CNT)
   txtQuantity.Text = mArray4(row, CONST_SD_QUANTITY)
   
   pTmpCode = mArray3(cboEqSetType.listindex + 1, CONST_EQ_SET_TYPE_CODE)
   
      
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HilightGrid2")
   Err.Raise gErrhandler.LastErrNo, "HilightGrid2", gErrhandler.LastErrMsg
End Function

Private Sub GridEx2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If mArray4.ItemCount <> 1 Then GoTo BEFORE_EXIT
   Call HilightGrid2
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridEx2_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridEx2_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call HilightGrid2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridEx2_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

' ****************************************************************************************************************
Private Sub txtFrameGrpName_Change()
On Error GoTo ErrHandle

   txtFrameGrpDesc.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFrameGrpName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtFrameGrpName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtFrameGrpName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFrameGrpName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtFrameGrpName_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = 13 Then
      If Trim$(txtFrameGrpName.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEqType Then GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtFrameGrpName_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateEqType() As Boolean
On Error GoTo ErrHandle
Dim sEngName As String

   ValidateEqType = False
   
   If txtFrameGrpName.Text = "" Then
      mLock.UnlockUI: If txtFrameGrpName.enabled Then txtFrameGrpName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadDataEqGrp(txtFrameGrpName.Text, sEngName) Then
      mLock.UnlockUI: If txtFrameGrpName.enabled Then txtFrameGrpName.SetFocus
      GoTo BEFORE_EXIT
   End If

   ValidateEqType = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEqType")
   Err.Raise gErrhandler.LastErrNo, "ValidateEqType", gErrhandler.LastErrMsg
End Function



