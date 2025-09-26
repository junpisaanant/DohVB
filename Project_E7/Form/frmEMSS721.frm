VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS721 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาทะเบียนพัสดุ"
   ClientHeight    =   6345
   ClientLeft      =   1245
   ClientTop       =   4365
   ClientWidth     =   9510
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6345
   ScaleWidth      =   9510
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      ForeColor       =   &H00000000&
      Height          =   1560
      Left            =   60
      TabIndex        =   11
      Top             =   75
      Width           =   9375
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   7920
         TabIndex        =   6
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   7920
         TabIndex        =   7
         Top             =   600
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtMakeNo 
         Height          =   315
         Left            =   1335
         TabIndex        =   2
         Top             =   720
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin EMS.SmartTextBox txtPartName 
         Height          =   315
         Left            =   3825
         TabIndex        =   5
         Top             =   1125
         Width           =   4005
         _ExtentX        =   7064
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
         Left            =   3825
         TabIndex        =   3
         Top             =   720
         Width           =   4005
         _ExtentX        =   7064
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtTypeNo 
         Height          =   315
         Left            =   1335
         TabIndex        =   0
         Top             =   315
         Width           =   1275
         _ExtentX        =   2249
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
      Begin EMS.SmartTextBox txtTypeName 
         Height          =   315
         Left            =   3825
         TabIndex        =   1
         Top             =   315
         Width           =   4005
         _ExtentX        =   7064
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtPartNo 
         Height          =   315
         Left            =   1350
         TabIndex        =   4
         Top             =   1125
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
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
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสประเภทพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   105
         TabIndex        =   17
         Top             =   375
         Width           =   1155
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อประเภทพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   2700
         TabIndex        =   16
         Top             =   375
         Width           =   1065
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อยี่ห้อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   2955
         TabIndex        =   15
         Top             =   780
         Width           =   810
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสยี่ห้อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   360
         TabIndex        =   14
         Top             =   780
         Width           =   900
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   5
         Left            =   3255
         TabIndex        =   13
         Top             =   1185
         Width           =   510
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   300
         TabIndex        =   12
         Top             =   1185
         Width           =   960
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Enabled         =   0   'False
      Height          =   375
      Left            =   60
      TabIndex        =   9
      Top             =   5895
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8220
      TabIndex        =   10
      Top             =   5895
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4095
      Left            =   60
      TabIndex        =   8
      Top             =   1695
      Width           =   9390
      _ExtentX        =   16563
      _ExtentY        =   7223
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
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
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS721.frx":0000
      FormatStyle(2)  =   "frmEMSS721.frx":015C
      FormatStyle(3)  =   "frmEMSS721.frx":020C
      FormatStyle(4)  =   "frmEMSS721.frx":02C0
      FormatStyle(5)  =   "frmEMSS721.frx":0398
      FormatStyle(6)  =   "frmEMSS721.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS721.frx":0530
   End
End
Attribute VB_Name = "frmEMSS721"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS721"
Private Const TITLE_NAME = "ค้นหาทะเบียนพัสดุ"
Private Const SCREEN_ID = "EMSS721"

Private Const CONST_COL_COUNT = 35
Private Const CONST_PART_TYPE_NAME = 0
Private Const CONST_MAKE_CODE = 1
Private Const CONST_PART_CODE = 2
Private Const CONST_MAKE_NAME = 3
Private Const CONST_PART_NAME = 4
Private Const CONST_PART_MODEL = 5
Private Const CONST_UNIT_SHORT_NAME = 6
Private Const CONST_OK = 7
Private Const CONST_CREATE_ORG_NAME = 8
Private Const CONST_PART_TYPE_ID = 9
Private Const CONST_PART_TYPE_CODE = 10
Private Const CONST_UNIT_ID = 11
Private Const CONST_UNIT_CODE = 12
Private Const CONST_MAKE_ID = 13
Private Const CONST_PART_SIZE = 14
Private Const CONST_REMARK = 15
Private Const CONST_STATUS = 16
Private Const CONST_CREATE_ORG_ID = 17
Private Const CONST_CREATE_ORG_CODE = 18
Private Const CONST_CREATE_USER = 19
Private Const CONST_CREATE_DATE = 20
Private Const CONST_UPDATE_USER = 21
Private Const CONST_UPDATE_DATE = 22
Private Const CONST_PART_ID = 23
Private Const CONST_INV_ID = 24
Private Const CONST_WAREHOUSE = 28
Private Const CONST_LOWER_LIMIT = 29
Private Const CONST_UPPER_LIMIT = 30
Private Const CONST_LAST_JOURNAL = 31
Private Const CONST_BAL_FORWARD = 32
Private Const CONST_TOT_STOCK = 33
Private Const CONST_PART_STATUS = 34


Private m632_PART_ID As String
Private m632_UNIT_ID As String
Private m632_MAKE_ID As String
Private m632_INV_ID As String
Private m632_MAKE_CODE As String
Private m632_MAKE_NAME As String
Private m632_PART_CODE As String
Private m632_PART_NAME As String
Private m632_PART_TYPE_ID As String
Private m632_PART_TYPE_CODE As String
Private m632_PART_TYPE_NAME As String
Private m632_UNIT_CODE As String
Private m632_UNIT_SHORT_NAME As String
Private m632_PART_SIZE As String
Private m632_PART_MODEL As String
Private m632_WAREHOUSE As String
Private m632_REMARK As String
Private m632_UPPER_LIMIT As String
Private m632_LOWER_LIMIT As String
Private m632_STATUS As String
Private m632_CREATE_USER As String
Private m632_CREATE_DATE As String
Private m632_UPDATE_USER As String
Private m632_UPDATE_DATE As String
Private m632_PART_STATUS As String


Private mCArray As CGrdArray
Private mCGridEx As CGridEX
Private m_lMousePointer As Long
Private m_colClsInventory As Collection
Private iModeOld As Enum_ScrMode
Private m_blnChoose As Boolean
Private mPartCode As String
Private mPartTypeCode As String
Private mPartTypeName As String

Private lost_type_no As String
Private lost_type_name As String
Private lost_make_no As String
Private lost_make_name As String
Private lost_part_no As String
Private lost_part_name As String

Private mMAKE_CODE As String
Private mFORM As String
Private mClsInventory As clsInventory
Private mOrgID As String

Private mCondPartStatus As String


'##################################################################################################
'### Property #### Property #### Property #### Property #### Property #### Property #### Property #
'##################################################################################################
Public Property Get Choose() As Boolean
   Choose = m_blnChoose
End Property

Public Property Get ColClsInventory() As Collection
   Set ColClsInventory = m_colClsInventory
End Property

Public Property Get gClsInventory() As clsInventory
   Set gClsInventory = mClsInventory
End Property

Public Property Let ModeOld(pData As Enum_ScrMode)
   iModeOld = pData
End Property

Public Property Get ModeOld() As Enum_ScrMode
   ModeOld = iModeOld
End Property

Public Property Let PartTypeCode(PART_TYPE_CODE As String)
   mPartTypeCode = PART_TYPE_CODE
End Property

Public Property Let OrgID(value As String)
   mOrgID = value
End Property

'##################################################################################################
Public Property Get gPART_ID() As String
   gPART_ID = m632_PART_ID
End Property
Public Property Get gUNIT_ID() As String
   gUNIT_ID = m632_UNIT_ID
End Property
Public Property Get gMAKE_ID() As String
   gMAKE_ID = m632_MAKE_ID
End Property
Public Property Get gINV_ID() As String
   gINV_ID = m632_INV_ID
End Property
Public Property Get gMAKE_CODE() As String
   gMAKE_CODE = m632_MAKE_CODE
End Property

Public Property Let gMAKE_CODE(ByVal pData As String)
    m632_MAKE_CODE = pData
End Property

Public Property Get gMAKE_NAME() As String
   gMAKE_NAME = m632_MAKE_NAME
End Property

Public Property Let gMAKE_NAME(ByVal pData As String)
   m632_MAKE_NAME = pData
End Property


Public Property Get gPART_CODE() As String
   gPART_CODE = m632_PART_CODE
End Property
Public Property Get gPART_NAME() As String
   gPART_NAME = m632_PART_NAME
End Property
Public Property Get gPART_TYPE_ID() As String
   gPART_TYPE_ID = m632_PART_TYPE_ID
End Property
Public Property Get gPART_TYPE_CODE() As String
   gPART_TYPE_CODE = m632_PART_TYPE_CODE
End Property
Public Property Get gPART_TYPE_NAME() As String
   gPART_TYPE_NAME = m632_PART_TYPE_NAME
End Property

Public Property Get gUNIT_CODE() As String
   gUNIT_CODE = m632_UNIT_CODE
End Property
Public Property Get gUNIT_SHORT_NAME() As String
   gUNIT_SHORT_NAME = m632_UNIT_SHORT_NAME
End Property
Public Property Get gPART_SIZE() As String
   gPART_SIZE = m632_PART_SIZE
End Property
Public Property Get gPART_MODEL() As String
   gPART_MODEL = m632_PART_MODEL
End Property
Public Property Get gWAREHOUSE() As String
   gWAREHOUSE = m632_WAREHOUSE
End Property

Public Property Get gREMARK() As String
   gREMARK = m632_REMARK
End Property
Public Property Get gUPPER_LIMIT() As String
   gUPPER_LIMIT = m632_UPPER_LIMIT
End Property
Public Property Get gLOWER_LIMIT() As String
   gLOWER_LIMIT = m632_LOWER_LIMIT
End Property
Public Property Get gStatus() As String
   gStatus = m632_STATUS
End Property
Public Property Get gCREATE_USER() As String
   gCREATE_USER = m632_CREATE_USER
End Property

Public Property Get gCREATE_DATETIME() As String
   gCREATE_DATETIME = m632_CREATE_DATE
End Property
Public Property Get gUPDATE_USER() As String
   gUPDATE_USER = m632_UPDATE_USER
End Property
Public Property Get gUPDATE_DATETIME() As String
   gUPDATE_DATETIME = m632_UPDATE_DATE
End Property
Public Property Get gPART_STATUS() As String
   gPART_STATUS = m632_PART_STATUS
End Property

Public Property Let lMAKE_CODE(pData As String)
   mMAKE_CODE = pData
End Property
Public Property Let lFRM(pData As String)
   mFORM = pData
End Property

Public Property Let CondPartStatus(pData As String)
   mCondPartStatus = pData
End Property
'##################################################################################################



'#################################################################################################
'##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
'#################################################################################################
'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------
Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   Call ClearField
   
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
      
   If MyChooseClick Then
      Me.Hide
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

Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle
Dim oInventory As clsInventory
   If Not grdData.RowCount > 0 Then GoTo BEFORE_EXIT
   MyChooseClick = False
   Set oInventory = New clsInventory
   Set m_colClsInventory = New Collection
   With grdData
      'Add by Suebsak
      m632_PART_ID = mCArray(.row, CONST_PART_ID)
      m632_UNIT_ID = mCArray(.row, CONST_UNIT_ID)
      m632_MAKE_ID = mCArray(.row, CONST_MAKE_ID)
      m632_INV_ID = mCArray(.row, CONST_INV_ID)
      m632_MAKE_CODE = mCArray(.row, CONST_MAKE_CODE)
      m632_MAKE_NAME = mCArray(.row, CONST_MAKE_NAME)
      m632_PART_CODE = mCArray(.row, CONST_PART_CODE)
      m632_PART_NAME = mCArray(.row, CONST_PART_NAME)
      m632_PART_TYPE_ID = mCArray(.row, CONST_PART_TYPE_ID)
      m632_PART_TYPE_CODE = mCArray(.row, CONST_PART_TYPE_CODE)
      m632_PART_TYPE_NAME = mCArray(.row, CONST_PART_TYPE_NAME)
      m632_UNIT_CODE = mCArray(.row, CONST_UNIT_CODE)
      m632_UNIT_SHORT_NAME = mCArray(.row, CONST_UNIT_SHORT_NAME)
      m632_PART_SIZE = mCArray(.row, CONST_PART_SIZE)
      m632_PART_MODEL = mCArray(.row, CONST_PART_MODEL)
      m632_WAREHOUSE = mCArray(.row, CONST_WAREHOUSE)
      m632_REMARK = mCArray(.row, CONST_REMARK)
      m632_UPPER_LIMIT = mCArray(.row, CONST_UPPER_LIMIT)
      m632_LOWER_LIMIT = mCArray(.row, CONST_LOWER_LIMIT)
      m632_STATUS = mCArray(.row, CONST_STATUS)
      m632_CREATE_USER = mCArray(.row, CONST_CREATE_USER)
      m632_CREATE_DATE = mCArray(.row, CONST_CREATE_DATE)
      m632_UPDATE_USER = mCArray(.row, CONST_UPDATE_USER)
      m632_UPDATE_DATE = mCArray(.row, CONST_UPDATE_DATE)
      m632_PART_STATUS = mCArray(.row, CONST_PART_STATUS)
      'End of Add by Suebsak
      oInventory.PartID = mCArray(.row, CONST_PART_ID)
      oInventory.PartCode = mCArray(.row, CONST_PART_CODE)
      oInventory.PartName = mCArray(.row, CONST_PART_NAME)
      oInventory.PartTypeID = mCArray(.row, CONST_PART_TYPE_ID)
      oInventory.PartTypeCode = mCArray(.row, CONST_PART_TYPE_CODE)
      oInventory.PartTypeName = mCArray(.row, CONST_PART_TYPE_NAME)
      oInventory.UnitID = mCArray(.row, CONST_UNIT_ID)
      oInventory.UnitCode = mCArray(.row, CONST_UNIT_CODE)
      oInventory.UnitName = mCArray(.row, CONST_UNIT_SHORT_NAME)
      oInventory.MakeID = mCArray(.row, CONST_MAKE_ID)
      oInventory.MakeCode = mCArray(.row, CONST_MAKE_CODE)
      oInventory.MakeName = mCArray(.row, CONST_MAKE_NAME)
      oInventory.PartSize = mCArray(.row, CONST_PART_SIZE)
      oInventory.PartModel = mCArray(.row, CONST_PART_MODEL)
      oInventory.Remark = mCArray(.row, CONST_REMARK)
      oInventory.Status = mCArray(.row, CONST_STATUS)
      oInventory.CrUser = mCArray(.row, CONST_CREATE_USER)
      oInventory.CrDate = mCArray(.row, CONST_CREATE_DATE)
      oInventory.UUser = mCArray(.row, CONST_UPDATE_USER)
      oInventory.UDate = mCArray(.row, CONST_UPDATE_DATE)
      
      oInventory.InvID = mCArray(.row, CONST_INV_ID)
      oInventory.Warehouse = mCArray(.row, CONST_WAREHOUSE)
      
      If Len(mCArray(.row, CONST_LOWER_LIMIT)) <> 0 Then
         oInventory.Lower = CLng(mCArray(.row, CONST_LOWER_LIMIT))
      Else
         oInventory.Lower = 0
      End If
      
      If Len(mCArray(.row, CONST_UPPER_LIMIT)) <> 0 Then
         oInventory.Upper = CLng(mCArray(.row, CONST_UPPER_LIMIT))
      Else
         oInventory.Upper = 0
      End If
      
      oInventory.LastJournal = mCArray(.row, CONST_LAST_JOURNAL)
      oInventory.BalForward = mCArray(.row, CONST_BAL_FORWARD)
      oInventory.TotStock = mCArray(.row, CONST_TOT_STOCK)
      
      Set mClsInventory = oInventory
      m_colClsInventory.Add oInventory
      
      mPartCode = mCArray(.row, CONST_PART_CODE)
      
  End With
   m_blnChoose = True
   MyChooseClick = True
BEFORE_EXIT:
   Set oInventory = Nothing
   Exit Function
ErrHandle:
   Set oInventory = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField
   cmdChoose.Enabled = False
   mLock.UnlockUI
   If txtTypeNo.Enabled Then
      txtTypeNo.SetFocus
   End If
      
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

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   m_blnChoose = False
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then
      Call GridRebind(0)
      GoTo BEFORE_EXIT
   End If
   
   If MySearchClick Then
      Call SaveValue
      If grdData.ItemCount > 0 Then
         cmdChoose.Enabled = True
      End If
   Else
      Call ClearValue
      Call GridRebind(0)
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

Private Sub SaveValue()
On Error GoTo ErrHandle
    
    lost_type_no = Trim$(txtTypeNo.Text)
    lost_type_name = Trim$(txtTypeName.Text)
    lost_make_no = Trim$(txtMakeNo.Text)
    lost_make_name = Trim$(txtMakeName.Text)
    lost_part_no = Trim$(txtPartNo.Text)
    lost_part_name = Trim$(txtPartName.Text)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveValue")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearValue()
On Error GoTo ErrHandle
   
    lost_type_no = ""
    lost_type_name = ""
    lost_make_no = ""
    lost_make_name = ""
    lost_part_no = ""
    lost_part_name = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearValue")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function MySearchClick() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim RowCount As Long
Dim sData As String
Dim sTCode As String, sTName As String, sPCode As String, sPName As String, sMCode As String, sMName As String
Dim blnTCode As String, blnTName As String, blnPCode As String, blnPName As String, blnMCode As String, blnMName As String
Dim pData() As String
Dim i As Long
Dim blnCondition As Boolean
Dim sSTATUS As String

Dim INV_ID As String
Dim PART_ID As String
Dim PART_CODE As String
Dim PART_NAME As String
Dim PART_TYPE_ID As String
Dim PART_TYPE_CODE As String
Dim PART_TYPE_NAME As String
Dim UNIT_ID As String
Dim UNIT_CODE As String
Dim UNIT_SHORT_NAME As String

Dim MAKE_ID As String
Dim make_code As String
Dim MAKE_NAME As String
Dim PART_SIZE As String
Dim PART_MODEL As String
Dim Warehouse As String
Dim LOWER_LIMIT As String
Dim UPPER_LIMIT As String
Dim LAST_JOURNAL As String
Dim BAL_FORWARD As String

Dim TOT_STOCK As String
Dim Remark As String
Dim Status As String
Dim CREATE_USER As String
Dim CREATE_DATETIME As String
Dim UPDATE_USER As String
Dim UPDATE_DATETIME As String
Dim partStatus As String

Dim out_INV_ID As String
Dim out_PART_ID As String
Dim out_PART_CODE As String
Dim out_PART_NAME As String
Dim out_PART_TYPE_ID As String
Dim out_PART_TYPE_CODE As String
Dim out_PART_TYPE_NAME As String
Dim out_UNIT_ID As String
Dim out_UNIT_CODE As String
Dim out_UNIT_SHORT_NAME As String

Dim out_MAKE_ID As String
Dim out_MAKE_CODE As String
Dim out_MAKE_NAME As String
Dim out_PART_SIZE As String
Dim out_PART_MODEL As String
Dim out_WAREHOUSE As String
Dim out_LOWER_LIMIT As String
Dim out_UPPER_LIMIT As String
Dim out_LAST_JOURNAL As String
Dim out_BAL_FORWARD As String

Dim out_TOT_STOCK As String
Dim out_remark As String
Dim out_Status As String
Dim out_CREATE_USER As String
Dim out_CREATE_DATETIME As String
Dim out_UPDATE_USER As String
Dim out_UPDATE_DATETIME As String
Dim out_part_status As String

Dim lng_INV_ID As Long
Dim lng_PART_ID As Long
Dim lng_PART_CODE As Long
Dim lng_PART_NAME As Long
Dim lng_PART_TYPE_ID As Long
Dim lng_PART_TYPE_CODE As Long
Dim lng_PART_TYPE_NAME As Long
Dim lng_UNIT_ID As Long
Dim lng_UNIT_CODE As Long
Dim lng_UNIT_SHORT_NAME As Long

Dim lng_MAKE_ID As Long
Dim lng_MAKE_CODE As Long
Dim lng_MAKE_NAME As Long
Dim lng_PART_SIZE As Long
Dim lng_PART_MODEL As Long
Dim lng_WAREHOUSE As Long
Dim lng_LOWER_LIMIT As Long
Dim lng_UPPER_LIMIT As Long
Dim lng_LAST_JOURNAL As Long
Dim lng_BAL_FORWARD As Long

Dim lng_TOT_STOCK As Long
Dim lng_REMARK As Long
Dim lng_Status As Long
Dim lng_CREATE_USER As Long
Dim lng_CREATE_DATETIME As Long
Dim lng_UPDATE_USER As Long
Dim lng_UPDATE_DATETIME As Long
Dim lng_PART_STATUS As Long

Dim blnEOF As Boolean
Dim blnFlagOverLimitRows As Boolean

   MySearchClick = False
   sTCode = Trim$(txtTypeNo.Text)
   sTName = Trim$(txtTypeName.Text)
   sPCode = txtPartNo.Text 'Not trim
   sPName = Trim$(txtPartName.Text)
   sMCode = Trim$(txtMakeNo.Text)
   sMName = Trim$(txtMakeName.Text)
   sSTATUS = "Y"
   
   mCArray.Clear
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   blnCondition = False
   If Not sTCode = "" Then
      blnCondition = True
      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_CODE", sTCode) Then GoTo BEFORE_EXIT
   End If
   If Not sTName = "" Then
      blnCondition = True
      Call ReplaceStarWithPercent(sTName, blnTName)
      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME", sTName) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME_LIKE", blnTName) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   End If
   If Not sPCode = "" Then
      Call ReplaceStarWithPercent(sPCode, blnPCode)
      blnCondition = True
      If Not SASDAddVar(gSASc, pSASD, "PART_CODE", sPCode) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "PART_CODE_LIKE", blnPCode) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "PART_CODE_LIKE", "N") Then GoTo BEFORE_EXIT
   End If
   If Not sPName = "" Then
      blnCondition = True
      Call ReplaceStarWithPercent(sPName, blnPName)
      If Not SASDAddVar(gSASc, pSASD, "PART_NAME", sPName) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "PART_NAME_LIKE", blnPName) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "PART_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   End If
   If Not sMCode = "" Then
      blnCondition = True
      Call ReplaceStarWithPercent(sMCode, blnMCode)
      If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE", sMCode) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE_LIKE", blnMCode) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE_LIKE", "N") Then GoTo BEFORE_EXIT
   End If
   If Not sMName = "" Then
      blnCondition = True
      Call ReplaceStarWithPercent(sMName, blnMName)
      If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME", sMName) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME_LIKE", blnMName) Then GoTo BEFORE_EXIT
   Else
      If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_ID", SmartIIf(Len(mOrgID) = 0, gUser.Org_ID, mOrgID)) Then GoTo BEFORE_EXIT
   
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", sSTATUS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "PART_STATUS", mCondPartStatus) Then GoTo BEFORE_EXIT
   If Not blnCondition Then
       Call MsgBox(GetMsg(Require_Condition), vbExclamation)
       GoTo BEFORE_EXIT
   End If
  
'   lngOutCode = gSASc.CallService("E6_LstInventory", pSASD, 60)
'   If lngOutCode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSASc, "E6_LstInventory", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   sData = gSASc.SASDGetValue(lngOutCode, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้

      blnFlagOverLimitRows = True
   
   ElseIf Not SASDShow_Return_Get(gSASc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   
   sData = gSASc.SASDGetValue(lngOutCode, "ROW_COUNT")
   RowCount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   out_INV_ID = SASDGetValue(gSASc, lngOutCode, "INV_ID")
   out_PART_ID = SASDGetValue(gSASc, lngOutCode, "PART_ID")
   out_PART_CODE = SASDGetValue(gSASc, lngOutCode, "PART_CODE")
   out_PART_NAME = SASDGetValue(gSASc, lngOutCode, "PART_NAME")
   out_PART_TYPE_ID = SASDGetValue(gSASc, lngOutCode, "PART_TYPE_ID")
   out_PART_TYPE_CODE = SASDGetValue(gSASc, lngOutCode, "PART_TYPE_CODE")
   out_PART_TYPE_NAME = SASDGetValue(gSASc, lngOutCode, "PART_TYPE_NAME")
   out_UNIT_ID = SASDGetValue(gSASc, lngOutCode, "UNIT_ID")
   out_UNIT_CODE = SASDGetValue(gSASc, lngOutCode, "UNIT_CODE")
   out_UNIT_SHORT_NAME = SASDGetValue(gSASc, lngOutCode, "UNIT_SHORT_NAME")

   out_MAKE_ID = SASDGetValue(gSASc, lngOutCode, "MAKE_ID")
   out_MAKE_CODE = SASDGetValue(gSASc, lngOutCode, "MAKE_CODE")
   out_MAKE_NAME = SASDGetValue(gSASc, lngOutCode, "MAKE_NAME")
   out_PART_SIZE = SASDGetValue(gSASc, lngOutCode, "PART_SIZE")
   out_PART_MODEL = SASDGetValue(gSASc, lngOutCode, "PART_MODEL")
   out_WAREHOUSE = SASDGetValue(gSASc, lngOutCode, "WAREHOUSE")
   out_LOWER_LIMIT = SASDGetValue(gSASc, lngOutCode, "LOWER_LIMIT")
   out_UPPER_LIMIT = SASDGetValue(gSASc, lngOutCode, "UPPER_LIMIT")
   out_LAST_JOURNAL = SASDGetValue(gSASc, lngOutCode, "LAST_JOURNAL")
   out_BAL_FORWARD = SASDGetValue(gSASc, lngOutCode, "BAL_FORWARD")

   out_TOT_STOCK = SASDGetValue(gSASc, lngOutCode, "TOT_STOCK")
   out_remark = SASDGetValue(gSASc, lngOutCode, "REMARK")
   out_Status = SASDGetValue(gSASc, lngOutCode, "STATUS")
   out_CREATE_USER = SASDGetValue(gSASc, lngOutCode, "CREATE_USER")
   out_CREATE_DATETIME = SASDGetValue(gSASc, lngOutCode, "CREATE_DATETIME")
   out_UPDATE_USER = SASDGetValue(gSASc, lngOutCode, "UPDATE_USER")
   out_UPDATE_DATETIME = SASDGetValue(gSASc, lngOutCode, "UPDATE_DATETIME")
   out_part_status = SASDGetValue(gSASc, lngOutCode, "PART_STATUS")
   
   lng_INV_ID = 1:  lng_PART_ID = 1
   lng_PART_CODE = 1: lng_PART_NAME = 1
   lng_PART_TYPE_ID = 1: lng_PART_TYPE_CODE = 1
   lng_PART_TYPE_NAME = 1: lng_UNIT_ID = 1
   lng_UNIT_CODE = 1: lng_UNIT_SHORT_NAME = 1
   
   lng_MAKE_ID = 1: lng_MAKE_CODE = 1
   lng_MAKE_NAME = 1: lng_PART_SIZE = 1
   lng_PART_MODEL = 1: lng_WAREHOUSE = 1
   lng_LOWER_LIMIT = 1: lng_UPPER_LIMIT = 1
   lng_LAST_JOURNAL = 1: lng_BAL_FORWARD = 1
   
   lng_TOT_STOCK = 1: lng_REMARK = 1
   lng_Status = 1: lng_CREATE_USER = 1
   lng_CREATE_DATETIME = 1: lng_UPDATE_USER = 1
   lng_UPDATE_DATETIME = 1
   lng_PART_STATUS = 1
   
   For i = 0 To RowCount - 1
      pData(CONST_PART_CODE) = GetParam(out_PART_CODE, lng_PART_CODE, blnEOF)
      pData(CONST_PART_NAME) = Trim$(GetParam(out_PART_NAME, lng_PART_NAME, blnEOF))
      pData(CONST_PART_TYPE_ID) = Trim$(GetParam(out_PART_TYPE_ID, lng_PART_TYPE_ID, blnEOF))
      pData(CONST_PART_TYPE_CODE) = Trim$(GetParam(out_PART_TYPE_CODE, lng_PART_TYPE_CODE, blnEOF))
      pData(CONST_PART_TYPE_NAME) = Trim$(GetParam(out_PART_TYPE_NAME, lng_PART_TYPE_NAME, blnEOF))
      pData(CONST_UNIT_ID) = Trim$(GetParam(out_UNIT_ID, lng_UNIT_ID, blnEOF))
      pData(CONST_UNIT_CODE) = Trim$(GetParam(out_UNIT_CODE, lng_UNIT_CODE, blnEOF))
      pData(CONST_UNIT_SHORT_NAME) = Trim$(GetParam(out_UNIT_SHORT_NAME, lng_UNIT_SHORT_NAME, blnEOF))
      pData(CONST_PART_SIZE) = Trim$(GetParam(out_PART_SIZE, lng_PART_SIZE, blnEOF))
      pData(CONST_PART_MODEL) = Trim$(GetParam(out_PART_MODEL, lng_PART_MODEL, blnEOF))
      pData(CONST_REMARK) = Trim$(GetParam(out_remark, lng_REMARK, blnEOF))
      pData(CONST_STATUS) = Trim$(GetParam(out_Status, lng_Status, blnEOF))
      pData(CONST_CREATE_USER) = Trim$(GetParam(out_CREATE_USER, lng_CREATE_USER, blnEOF))
      pData(CONST_CREATE_DATE) = Trim$(GetParam(out_CREATE_DATETIME, lng_CREATE_DATETIME, blnEOF))
      pData(CONST_UPDATE_USER) = Trim$(GetParam(out_UPDATE_USER, lng_UPDATE_USER, blnEOF))
      pData(CONST_UPDATE_DATE) = Trim$(GetParam(out_UPDATE_DATETIME, lng_UPDATE_DATETIME, blnEOF))
      pData(CONST_PART_ID) = Trim$(GetParam(out_PART_ID, lng_PART_ID, blnEOF))
      pData(CONST_INV_ID) = Trim$(GetParam(out_INV_ID, lng_INV_ID, blnEOF))
      pData(CONST_MAKE_ID) = Trim$(GetParam(out_MAKE_ID, lng_MAKE_ID, blnEOF))
      pData(CONST_MAKE_CODE) = Trim$(GetParam(out_MAKE_CODE, lng_MAKE_CODE, blnEOF))
      pData(CONST_MAKE_NAME) = Trim$(GetParam(out_MAKE_NAME, lng_MAKE_NAME, blnEOF))
      pData(CONST_WAREHOUSE) = Trim$(GetParam(out_WAREHOUSE, lng_WAREHOUSE, blnEOF))
      pData(CONST_LOWER_LIMIT) = Trim$(GetParam(out_LOWER_LIMIT, lng_LOWER_LIMIT, blnEOF))
      pData(CONST_UPPER_LIMIT) = Trim$(GetParam(out_UPPER_LIMIT, lng_UPPER_LIMIT, blnEOF))
      pData(CONST_LAST_JOURNAL) = Trim$(GetParam(out_LAST_JOURNAL, lng_LAST_JOURNAL, blnEOF))
      pData(CONST_BAL_FORWARD) = Trim$(GetParam(out_BAL_FORWARD, lng_BAL_FORWARD, blnEOF))
      pData(CONST_TOT_STOCK) = Trim$(GetParam(out_TOT_STOCK, lng_TOT_STOCK, blnEOF))
      pData(CONST_PART_STATUS) = Trim$(GetParam(out_part_status, lng_PART_STATUS, blnEOF))
   
      If pData(CONST_STATUS) = "Y" Then
         pData(CONST_OK) = PART_STATUS_DESC_Y
         If pData(CONST_PART_STATUS) = PART_STATUS_P Then
            pData(CONST_OK) = pData(CONST_OK) & " (" & PART_STATUS_DESC_P & ")"
         End If
      ElseIf pData(CONST_STATUS) = "N" Then
         pData(CONST_OK) = PART_STATUS_DESC_N
      End If
      mCArray.Add pData
   Next i

   mCGridEx.Rebind
   MySearchClick = True
   
   
   If blnFlagOverLimitRows Then
      Call GetResMsg(0, GetMsg(Over_Limit_Data_Return, "[" & RowCount & " Records]" & vbNewLine), , vbInformation, MSG_TITLE_INFORMATION)
   End If

   mCGridEx.Rebind
   MySearchClick = True
   
   If Not SASDFree(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
   Err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
End Function

'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call LoadDataMake
   'm_lMousePointer = Screen.MousePointer
   
   If mMAKE_CODE <> "" Then
      txtMakeNo.Text = mMAKE_CODE
   End If
   
   If mPartTypeCode <> "" Then
      txtTypeNo.Text = mPartTypeCode
      txtTypeNo.Enabled = False
      Call GetPartType(mPartTypeName, mPartTypeCode)
      txtTypeName.Text = mPartTypeName
      txtTypeName.Enabled = False
   End If
   
   cmdChoose.Enabled = False
   Screen.MousePointer = vbDefault
   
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
   Set m_colClsInventory = Nothing
   Set mLock = Nothing
   'Screen.MousePointer = m_lMousePointer
   Set frmEMSS721 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'------------------------------------------------------------------------------------------------
'                                           Grid_Event
'------------------------------------------------------------------------------------------------
Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If gGrdHitTest Then
      If grdData.ItemCount = 0 Then GoTo BEFORE_EXIT
      If MyChooseClick Then
         Me.Hide
      End If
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

Private Sub grdData_MouseUp(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo ErrHandle
   If Not grdData.HitTest(X, Y) = jgexHTColumnHeader Then
      gGrdHitTest = True
   Else
      gGrdHitTest = False
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_MouseUp")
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
   Next obj
   Call ClearValue
   Call GridRebind(0)
   
   If cmdChoose.Enabled Then
      cmdChoose.Enabled = False
   End If
   
   If mFORM = "EMSS733" Then
      txtTypeNo.Text = "04"
      txtTypeNo.Locked = True
   End If
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   grdData.ItemCount = Item
   grdData.Rebind

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   Err.Raise gErrhandler.LastErrNo, "GridRebind", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CGrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทพัสดุ", 11, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่น", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อย่อหน่วยนับ", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยงานผุ้สร้าง", 14, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "", 0, jgexAlignCenter, , , False)
   m_TotalWidth = 35

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)


   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind
   mCGridEx.ColumnFormat(CONST_PART_TYPE_NAME + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_MAKE_CODE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_PART_CODE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_MAKE_NAME + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_PART_NAME + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_PART_MODEL + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_UNIT_SHORT_NAME + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_STATUS + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_CREATE_ORG_NAME + 1) = cfNone
      
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Public Property Get PartCode() As String
   PartCode = mPartCode
End Property
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim sCompare As Long
ValidateData = False

If (Trim$(txtMakeNo.Text) = "" And Trim$(txtMakeName.Text) = "" And Trim$(txtTypeNo.Text) = "" And _
   Trim$(txtTypeName.Text) = "" And Trim$(txtPartNo.Text) = "" And Trim$(txtPartName.Text) = "") Then
   Call MsgBox(GetMsg(Missing_Data, "ในการค้นหา"), vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub txtMakeName_Change()
On Error GoTo ErrHandle
   If lost_make_name <> "" Then
      lost_make_name = ""
      Call ClearField
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub txtMakeNo_Change()
On Error GoTo ErrHandle
   If lost_make_no <> "" Then
      lost_make_no = ""
      Call ClearField
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtPartName_Change()
On Error GoTo ErrHandle
   If lost_part_name <> "" Then
      lost_part_name = ""
      Call ClearField
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtPartNo_Change()
On Error GoTo ErrHandle
   If lost_part_no <> "" Then
      lost_part_no = ""
      Call ClearField
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtTypeName_Change()
On Error GoTo ErrHandle
   If lost_type_name <> "" Then
      lost_type_name = ""
      Call ClearField
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtTypeNo_Change()
On Error GoTo ErrHandle
   If lost_type_no <> "" Then
      lost_type_no = ""
      Call ClearField
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtTypeNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub LoadDataMake()
On Error GoTo ErrHandle

   txtMakeNo.Text = m632_MAKE_CODE
   txtMakeName.Text = m632_MAKE_NAME
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataMake")
   Err.Raise gErrhandler.LastErrNo, "LoadDataMake", gErrhandler.LastErrMsg
End Sub
