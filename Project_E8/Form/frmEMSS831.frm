VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS831 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาประเภทและชื่อพัสดุ"
   ClientHeight    =   4890
   ClientLeft      =   2700
   ClientTop       =   3000
   ClientWidth     =   8895
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4890
   ScaleWidth      =   8895
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7590
      TabIndex        =   10
      Top             =   4470
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   30
      TabIndex        =   9
      Top             =   4470
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      ForeColor       =   &H00000000&
      Height          =   1470
      Left            =   30
      TabIndex        =   11
      Top             =   0
      Width           =   8850
      Begin VB.CheckBox chkUnregisterPart 
         BackColor       =   &H80000014&
         Caption         =   "พัสดุที่ยังไม่ลงทะเบียน"
         Height          =   405
         Left            =   7410
         TabIndex        =   18
         Top             =   1020
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtPartCode 
         Height          =   315
         Left            =   1470
         TabIndex        =   2
         Top             =   1020
         Width           =   1335
         _ExtentX        =   2355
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
      Begin EMS.SmartTextBox txtPartTypeName 
         Height          =   315
         Left            =   4020
         TabIndex        =   3
         Top             =   240
         Width           =   3165
         _ExtentX        =   5583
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
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   7425
         TabIndex        =   7
         Top             =   630
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   7425
         TabIndex        =   6
         Top             =   270
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   4020
         TabIndex        =   4
         Top             =   660
         Width           =   3165
         _ExtentX        =   5583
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
      Begin EMS.SmartTextBox txtPartName 
         Height          =   315
         Left            =   4020
         TabIndex        =   5
         Top             =   1050
         Width           =   3165
         _ExtentX        =   5583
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
      Begin EMS.SmartTextBox txtMakeCode 
         Height          =   315
         Left            =   1470
         TabIndex        =   1
         Top             =   630
         Width           =   825
         _ExtentX        =   1455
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
      Begin EMS.SmartTextBox txtPartTypeCode 
         Height          =   315
         Left            =   1470
         TabIndex        =   0
         Top             =   240
         Width           =   825
         _ExtentX        =   1455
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
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสประเภทพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   240
         TabIndex        =   17
         Top             =   270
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
         Left            =   2880
         TabIndex        =   16
         Top             =   300
         Width           =   1065
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสยี่ห้อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   495
         TabIndex        =   15
         Top             =   630
         Width           =   900
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อยี่ห้อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   3
         Left            =   3135
         TabIndex        =   14
         Top             =   660
         Width           =   810
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   5
         Left            =   3330
         TabIndex        =   13
         Top             =   1035
         Width           =   615
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   435
         TabIndex        =   12
         Top             =   1005
         Width           =   960
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   2910
      Left            =   30
      TabIndex        =   8
      Top             =   1500
      Width           =   8820
      _ExtentX        =   15558
      _ExtentY        =   5133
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
      FormatStyle(1)  =   "frmEMSS831.frx":0000
      FormatStyle(2)  =   "frmEMSS831.frx":015C
      FormatStyle(3)  =   "frmEMSS831.frx":020C
      FormatStyle(4)  =   "frmEMSS831.frx":02C0
      FormatStyle(5)  =   "frmEMSS831.frx":0398
      FormatStyle(6)  =   "frmEMSS831.frx":0450
      FormatStyle(7)  =   "frmEMSS831.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS831.frx":0550
   End
End
Attribute VB_Name = "frmEMSS831"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS831"
Private Const SCREEN_ID = "EMSS831"
Private Const TITLE_NAME = "ค้นหาประเภทและชื่อพัสดุ"

Private Const CONST_COL_COUNT = 24
Private Const CONST_PART_TYPE_NAME = 0
Private Const CONST_MAKE_CODE = 1
Private Const CONST_PART_CODE = 2
Private Const CONST_MAKE_NAME = 3
Private Const CONST_PART_NAME = 4
Private Const CONST_PART_MODEL = 5
Private Const CONST_UNIT_SHORT_NAME = 6
Private Const CONST_CREATE_ORG_NAME = 7
Private Const CONST_OK = 8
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

Private Const CONST_REGISTERED_PART = "Y"           'พัสดุที่ลงทะเบียนแล้ว
Private Const CONST_UNREGISTERED_PART = "N"    'พัสดุที่ยังไม่ลงทะเบียน
Private Const CONST_ALL_PART = "A"                                'พัสดุทั้งหมด

Private mCArray As CGrdArray
Private mCGridEx As CGridEX
Private m_lMousePointer As Long
Private m_colClsPart As Collection
Private iModeOld As Enum_ScrMode
Private m_blnChoose As Boolean
Private m_MakeCode As String
Private mPartID As String
Private oPart As clsPart
Private mPartTypeCode As String
Private mPartTypeName As String
Private mFlagFuel As String
Private mShowRegisterdPart As Boolean
Private mFromSearchOrReport As Boolean


'##################################################################################################
'### Property #### Property #### Property #### Property #### Property #### Property #### Property #
'##################################################################################################
Public Property Get gConfirm() As Boolean
   gConfirm = m_blnChoose
End Property

Public Property Get gPartID() As String
   gPartID = oPart.PartID
End Property

Public Property Let gMakeCode(pData As String)
   m_MakeCode = pData
End Property

Public Property Set ColClsPart(pCllect As clsPart)
   Set oPart = pCllect
End Property

Public Property Get gClsPart() As clsPart
   Set gClsPart = oPart
End Property

Public Property Let gPartTypeCode(pCode As String)
   mPartTypeCode = pCode
End Property

Public Property Let gRegisterdPart(show As Boolean)
   mShowRegisterdPart = show
End Property

Public Property Let gFromSearchOrReport(value As Boolean)
   mFromSearchOrReport = value
End Property

Public Property Let gFlagFuel(pCode As String)
   mFlagFuel = pCode
End Property

'#################################################################################################
'##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
'#################################################################################################
'-------------------------------------------------------------------------------------------------
'                                           Command_Button_Event
'-------------------------------------------------------------------------------------------------
Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearField
   mLock.UnlockUI
   If txtPartTypeCode.Enabled Then txtPartTypeCode.SetFocus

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

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
      
   If MyChooseClick Then
      m_blnChoose = True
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

Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle
   Dim lRow As Long
   If Not grdData.RowCount > 0 Then GoTo BEFORE_EXIT
   MyChooseClick = False
   lRow = grdData.RowIndex(grdData.row)
   
   Set oPart = New clsPart
   
   oPart.PartID = mCArray(lRow, CONST_PART_ID)
   oPart.PartCode = mCArray(lRow, CONST_PART_CODE)
   oPart.PartName = mCArray(lRow, CONST_PART_NAME)
   oPart.PartTypeCode = mCArray(lRow, CONST_PART_TYPE_CODE)
   oPart.PartTypeName = mCArray(lRow, CONST_PART_TYPE_NAME)
   oPart.UnitCode = mCArray(lRow, CONST_UNIT_CODE)
   oPart.UnitName = mCArray(lRow, CONST_UNIT_SHORT_NAME)
   oPart.MakeID = mCArray(lRow, CONST_MAKE_ID)
   oPart.MakeCode = mCArray(lRow, CONST_MAKE_CODE)
   oPart.MakeName = mCArray(lRow, CONST_MAKE_NAME)
   oPart.PartSize = mCArray(lRow, CONST_PART_SIZE)
   oPart.PartModel = mCArray(lRow, CONST_PART_MODEL)
   oPart.REMARK = mCArray(lRow, CONST_REMARK)
'   oPart.Status = mCArray(lRow, CONST_STATUS)
'   oPart.CreateOrgID = mCArray(lRow, CONST_CREATE_ORG_ID)
'   oPart.CreateOrgCode = mCArray(lRow, CONST_CREATE_ORG_CODE)
'   oPart.CreateOrgName = mCArray(lRow, CONST_CREATE_ORG_NAME)
'   oPart.CrUser = mCArray(lRow, CONST_CREATE_USER)
'   oPart.CrDate = mCArray(lRow, CONST_CREATE_DATE)
'   oPart.UUser = mCArray(lRow, CONST_UPDATE_USER)
'   oPart.UDate = mCArray(lRow, CONST_UPDATE_DATE)
   MyChooseClick = True
BEFORE_EXIT:
   
   Exit Function
ErrHandle:
   
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

If Trim$(txtPartCode.Text) = "" And Trim$(txtPartTypeCode.Text) = "" And Trim(txtMakeCode.Text) = "" And _
 Trim(txtPartTypeName.Text) = "" And Trim(txtMakeName.Text) = "" And Trim(txtPartName.Text) = "" Then
   Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
   mLock.UnlockUI
   txtPartTypeCode.SetFocus
   GoTo BEFORE_EXIT
End If

If Trim$(txtPartTypeCode.Text) <> "" Then
   If Len(Trim$(txtPartTypeCode.Text)) <> 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสประเภทพัสดุ", "[ตัวเลข 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtPartTypeCode.Enabled Then txtPartTypeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SearchPart Then GoTo BEFORE_EXIT
   If mCArray.ItemCount > 0 Then
      mLock.UnlockUI
      If grdData.Enabled Then grdData.SetFocus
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

'Private Function MySearchClick() As Boolean
'On Error GoTo ErrHandle
'   Dim pSASD As Long
'   Dim lngOutCode As Long
'   Dim Rowcount As Long
'   Dim sData As String
'   Dim sTCode As String, sTName As String, sPCode As String, sPName As String, sMCode As String, sMName As String
'   Dim blnTCode As String, blnTName As String, blnPCode As String, blnPName As String, blnMCode As String, blnMName As String
'   Dim out_PART_ID As String, out_PART_CODE As String
'   Dim out_PART_NAME As String, out_PART_TYPE_CODE As String
'   Dim out_PART_TYPE_NAME As String, out_UNIT_CODE As String
'   Dim out_UNIT_SHORT_NAME As String, out_MAKE_CODE As String
'   Dim out_MAKE_NAME As String, out_PART_SIZE As String
'   Dim out_PART_MODEL As String, out_REMARK As String
'   Dim out_STATUS As String
'
'   Dim lng_PART_ID As Long, lng_PART_CODE As Long
'   Dim lng_PART_NAME As Long, lng_PART_TYPE_CODE As Long
'   Dim lng_PART_TYPE_NAME As Long, lng_UNIT_CODE As Long
'   Dim lng_UNIT_SHORT_NAME As Long, lng_MAKE_CODE As Long
'   Dim lng_MAKE_NAME As Long, lng_PART_SIZE As Long
'   Dim lng_PART_MODEL As Long, lng_REMARK As Long
'   Dim lng_STATUS As Long
'   Dim pData() As String
'   Dim blnFlagOverLimitRows As Boolean
'   Dim i As Long
'   Dim blnCondition As Boolean, blnEOF As Boolean
'
'      MySearchClick = False
'      sTCode = Trim$(txtPartTypeCode.Text)
'      sTName = Trim$(txtPartTypeName.Text)
'      sPCode = Trim$(txtPartCode.Text)
'      sPName = Trim$(txtPartName.Text)
'      sMCode = Trim$(txtMakeCode.Text)
'      sMName = Trim$(txtMakeName.Text)
'
'      mCArray.Clear
'      mCGridEx.Rebind
'      pSASD = gSASc.SASDAlloc
'      If Not SASDClear(gSASc, pSASD) Then
'         GoTo BEFORE_EXIT
'      End If
'      If Not sTCode = "" Then
'         blnCondition = True
'         If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_CODE", sTCode) Then GoTo BEFORE_EXIT
'      End If
'      If Not sTName = "" Then
'         blnCondition = True
'         Call ReplaceStarWithPercent(sTName, blnTName)
'         If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME", sTName) Then GoTo BEFORE_EXIT
'         If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME_LIKE", blnTName) Then GoTo BEFORE_EXIT
'      Else
'         If Not SASDAddVar(gSASc, pSASD, "PART_TYPE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
'      End If
'      If Not sPCode = "" Then
'         Call ReplaceStarWithPercent(sPCode, blnPCode)
'         blnCondition = True
'         If Not SASDAddVar(gSASc, pSASD, "PART_CODE", sPCode) Then GoTo BEFORE_EXIT
'         If Not SASDAddVar(gSASc, pSASD, "PART_CODE_LIKE", blnPCode) Then GoTo BEFORE_EXIT
'      Else
'         If Not SASDAddVar(gSASc, pSASD, "PART_CODE_LIKE", "N") Then GoTo BEFORE_EXIT
'      End If
'      If Not sPName = "" Then
'         blnCondition = True
'         Call ReplaceStarWithPercent(sPName, blnPName)
'         If Not SASDAddVar(gSASc, pSASD, "PART_NAME", sPName) Then GoTo BEFORE_EXIT
'         If Not SASDAddVar(gSASc, pSASD, "PART_NAME_LIKE", blnPName) Then GoTo BEFORE_EXIT
'      Else
'         If Not SASDAddVar(gSASc, pSASD, "PART_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
'      End If
'      If Not sMCode = "" Then
'         blnCondition = True
'         Call ReplaceStarWithPercent(sMCode, blnMCode)
'         If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE", sMCode) Then GoTo BEFORE_EXIT
'         If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE_LIKE", blnMCode) Then GoTo BEFORE_EXIT
'      Else
'         If Not SASDAddVar(gSASc, pSASD, "MAKE_CODE_LIKE", "N") Then GoTo BEFORE_EXIT
'      End If
'      If Not sMName = "" Then
'         blnCondition = True
'         Call ReplaceStarWithPercent(sMName, blnMName)
'         If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME", sMName) Then GoTo BEFORE_EXIT
'         If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME_LIKE", blnMName) Then GoTo BEFORE_EXIT
'      Else
'         If Not SASDAddVar(gSASc, pSASD, "MAKE_NAME_LIKE", "N") Then GoTo BEFORE_EXIT
'      End If
'      If Not blnCondition Then
'          Call MsgBox(GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION)
'          GoTo BEFORE_EXIT
'      End If
'
'      If Not SASDAddVar(gSASc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar(gSASc, pSASD, "STATUS", "Y") Then GoTo BEFORE_EXIT
'
'      If Not CallService(gSASc, "E8_SrhPart", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then
'         GoTo BEFORE_EXIT
'      End If
'      sData = gSASc.SASDGetValue(lngOutCode, RET_CODE)
'      If val(sData) = RET_DATA_NOT_FOUND Then
'         mCGridEx.Rebind
'         Call GetResMsg(0, GetMsg(No_Data_Found), , vbInformation, MSG_TITLE_INFORMATION)
'         GoTo BEFORE_EXIT
'      ElseIf val(sData) = RET_OVER_MAX_LIMIT_ROW Then  ' มีข้อมูลเกิน limit ที่ตั้งไว้
'
'         blnFlagOverLimitRows = True
'
'      ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
'         sData = gSASc.SASDGetValue(lngOutCode, "RET_MSG")
'         Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
'         GoTo BEFORE_EXIT
'      End If
'
'      sData = gSASc.SASDGetValue(lngOutCode, ROW_COUNT)
'      Rowcount = val(sData)
'
'      out_PART_ID = SASDGetValue(gSASc, lngOutCode, "PART_ID")
'      out_PART_CODE = SASDGetValue(gSASc, lngOutCode, "PART_CODE")
'      out_PART_NAME = SASDGetValue(gSASc, lngOutCode, "PART_NAME")
'      out_PART_TYPE_CODE = SASDGetValue(gSASc, lngOutCode, "PART_TYPE_CODE")
'      out_PART_TYPE_NAME = SASDGetValue(gSASc, lngOutCode, "PART_TYPE_NAME")
'      out_UNIT_CODE = SASDGetValue(gSASc, lngOutCode, "UNIT_CODE")
'      out_UNIT_SHORT_NAME = SASDGetValue(gSASc, lngOutCode, "UNIT_SHORT_NAME")
'      out_MAKE_CODE = SASDGetValue(gSASc, lngOutCode, "MAKE_CODE")
'      out_MAKE_NAME = SASDGetValue(gSASc, lngOutCode, "MAKE_NAME")
'      out_PART_SIZE = SASDGetValue(gSASc, lngOutCode, "PART_SIZE")
'      out_PART_MODEL = SASDGetValue(gSASc, lngOutCode, "PART_MODEL")
'      out_REMARK = SASDGetValue(gSASc, lngOutCode, "REMARK")
'      out_STATUS = SASDGetValue(gSASc, lngOutCode, "STATUS")
'
'      ReDim pData(CONST_COL_COUNT - 1) As String
'
'      lng_PART_ID = 1: lng_PART_CODE = 1
'      lng_PART_NAME = 1: lng_PART_TYPE_CODE = 1:
'      lng_PART_TYPE_NAME = 1: lng_UNIT_CODE = 1:
'      lng_UNIT_SHORT_NAME = 1: lng_MAKE_CODE = 1:
'      lng_MAKE_NAME = 1: lng_PART_SIZE = 1:
'      lng_PART_MODEL = 1: lng_REMARK = 1:
'      lng_STATUS = 1
'
'      For i = 0 To Rowcount - 1
'         pData(CONST_PART_ID) = GetParam(out_PART_ID, lng_PART_ID, blnEOF)
'         pData(CONST_PART_CODE) = GetParam(out_PART_CODE, lng_PART_CODE, blnEOF)
'         pData(CONST_PART_NAME) = GetParam(out_PART_NAME, lng_PART_NAME, blnEOF)
'         pData(CONST_PART_TYPE_ID) = "0"
'         pData(CONST_PART_TYPE_CODE) = GetParam(out_PART_TYPE_CODE, lng_PART_TYPE_CODE, blnEOF)
'         pData(CONST_PART_TYPE_NAME) = GetParam(out_PART_TYPE_NAME, lng_PART_TYPE_NAME, blnEOF)
'         pData(CONST_UNIT_ID) = "0"
'         pData(CONST_UNIT_CODE) = GetParam(out_UNIT_CODE, lng_UNIT_CODE, blnEOF)
'         pData(CONST_UNIT_SHORT_NAME) = GetParam(out_UNIT_SHORT_NAME, lng_UNIT_SHORT_NAME, blnEOF)
'         pData(CONST_PART_SIZE) = GetParam(out_PART_SIZE, lng_PART_SIZE, blnEOF)
'         pData(CONST_PART_MODEL) = GetParam(out_PART_MODEL, lng_PART_MODEL, blnEOF)
'         pData(CONST_REMARK) = GetParam(out_REMARK, lng_REMARK, blnEOF)
'         pData(CONST_STATUS) = GetParam(out_STATUS, lng_STATUS, blnEOF)
'         pData(CONST_MAKE_CODE) = GetParam(out_MAKE_CODE, lng_MAKE_CODE, blnEOF)
'         pData(CONST_MAKE_NAME) = GetParam(out_MAKE_NAME, lng_MAKE_NAME, blnEOF)
'
'         pData(CONST_CREATE_ORG_ID) = "0"
'         pData(CONST_CREATE_ORG_CODE) = "0"
'         pData(CONST_CREATE_ORG_NAME) = "0"
'         pData(CONST_CREATE_USER) = "0"
'         pData(CONST_CREATE_DATE) = "0"
'         pData(CONST_UPDATE_USER) = "0"
'         pData(CONST_UPDATE_DATE) = "0"
'         pData(CONST_MAKE_ID) = "0"
'         If Trim$(pData(CONST_STATUS)) = FLAG_Y Then
'            pData(CONST_OK) = gOK
'            mCArray.Add pData
'         ElseIf Trim$(pData(CONST_STATUS)) = FLAG_N Then
'            pData(CONST_OK) = gCANCEL
'         End If
'         DoEvents
'      Next i
'
'      mCGridEx.Rebind
'
'      MySearchClick = True
'
'BEFORE_EXIT:
'   Call CallSASDFree(gSASc, pSASD, lngOutCode)
'   Exit Function
'ErrHandle:
'   Call CallSASDFree(gSASc, pSASD, lngOutCode)
'   Call gErrhandler.LogError(MODULE_NAME, "MySearchClick")
'   Err.Raise gErrhandler.LastErrNo, "MySearchClick", gErrhandler.LastErrMsg
'End Function

Private Function SearchPart() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim lngSin As Long
   Dim lngSout As Long
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strServiceName As String
   
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean
   
   Dim lngRowCount As Long
   Dim lngColCount As Long
   
   SearchPart = False
   
   strServiceName = "E8_SrhPart"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetType) Then
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtPartTypeCode.Text) <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "PART_TYPE_CODE", Trim$(txtPartTypeCode.Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(txtPartTypeName.Text) <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "PART_TYPE_NAME", Trim$(txtPartTypeName.Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(txtMakeCode.Text) <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "MAKE_CODE", Trim$(txtMakeCode.Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(txtMakeName.Text) <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "MAKE_NAME", Trim$(txtMakeName.Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(txtPartCode.Text) <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "PART_CODE", txtPartCode.Text) Then
         GoTo BEFORE_EXIT
      End If
   End If
   If Trim$(txtPartName.Text) <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "PART_NAME", Trim$(txtPartName.Text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   If mFromSearchOrReport Then
      If Not SASDAddVar(gSASc, lngSin, "SRH_TYPE", CONST_ALL_PART) Then
         GoTo BEFORE_EXIT
      End If
   Else
      If chkUnregisterPart.value = 1 Then
         If Not SASDAddVar(gSASc, lngSin, "SRH_TYPE", CONST_UNREGISTERED_PART) Then
            GoTo BEFORE_EXIT
         End If
      Else
         If Not SASDAddVar(gSASc, lngSin, "SRH_TYPE", CONST_REGISTERED_PART) Then
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   If mFlagFuel <> "" Then
      If Not SASDAddVar(gSASc, lngSin, "FLAG_FUEL", mFlagFuel) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   'Call Service
   If Not CallService(gSASc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   lngColCount = val(gSASc.SASDGetValue(lngSout, "COL_COUNT"))
   
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean
   
   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i
   
   aString(CONST_PART_ID) = SASDGetValue(gSASc, lngSout, "PART_ID")
   aString(CONST_PART_CODE) = SASDGetValue(gSASc, lngSout, "PART_CODE")
   aString(CONST_PART_NAME) = SASDGetValue(gSASc, lngSout, "PART_NAME")
   aString(CONST_PART_TYPE_CODE) = SASDGetValue(gSASc, lngSout, "PART_TYPE_CODE")
   aString(CONST_PART_TYPE_NAME) = SASDGetValue(gSASc, lngSout, "PART_TYPE_NAME")
   aString(CONST_UNIT_CODE) = SASDGetValue(gSASc, lngSout, "UNIT_CIDE")
   aString(CONST_UNIT_SHORT_NAME) = SASDGetValue(gSASc, lngSout, "UNIT_SHORT_NAME")
   aString(CONST_MAKE_ID) = SASDGetValue(gSASc, lngSout, "MAKE_ID")
   aString(CONST_MAKE_CODE) = SASDGetValue(gSASc, lngSout, "MAKE_CODE")
   aString(CONST_MAKE_NAME) = SASDGetValue(gSASc, lngSout, "MAKE_NAME")
   aString(CONST_PART_SIZE) = SASDGetValue(gSASc, lngSout, "PART_SIZE")
   aString(CONST_PART_MODEL) = SASDGetValue(gSASc, lngSout, "PART_MODEL")
   aString(CONST_REMARK) = SASDGetValue(gSASc, lngSout, "REMARK")
   aString(CONST_STATUS) = SASDGetValue(gSASc, lngSout, "STATUS")
   
   
   For i = 0 To lngRowCount - 1
   
      pData(CONST_PART_ID) = GetParam(aString(CONST_PART_ID), aStart(CONST_PART_ID), aEof(CONST_PART_ID))
      pData(CONST_PART_CODE) = GetParam(aString(CONST_PART_CODE), aStart(CONST_PART_CODE), aEof(CONST_PART_CODE))
      pData(CONST_PART_NAME) = GetParam(aString(CONST_PART_NAME), aStart(CONST_PART_NAME), aEof(CONST_PART_NAME))
      pData(CONST_PART_TYPE_CODE) = GetParam(aString(CONST_PART_TYPE_CODE), aStart(CONST_PART_TYPE_CODE), aEof(CONST_PART_TYPE_CODE))
      pData(CONST_PART_TYPE_NAME) = GetParam(aString(CONST_PART_TYPE_NAME), aStart(CONST_PART_TYPE_NAME), aEof(CONST_PART_TYPE_NAME))
      pData(CONST_UNIT_CODE) = GetParam(aString(CONST_UNIT_CODE), aStart(CONST_UNIT_CODE), aEof(CONST_UNIT_CODE))
      pData(CONST_UNIT_SHORT_NAME) = GetParam(aString(CONST_UNIT_SHORT_NAME), aStart(CONST_UNIT_SHORT_NAME), aEof(CONST_UNIT_SHORT_NAME))
      pData(CONST_MAKE_ID) = GetParam(aString(CONST_MAKE_ID), aStart(CONST_MAKE_ID), aEof(CONST_MAKE_ID))
      pData(CONST_MAKE_CODE) = GetParam(aString(CONST_MAKE_CODE), aStart(CONST_MAKE_CODE), aEof(CONST_MAKE_CODE))
      pData(CONST_MAKE_NAME) = GetParam(aString(CONST_MAKE_NAME), aStart(CONST_MAKE_NAME), aEof(CONST_MAKE_NAME))
      pData(CONST_PART_SIZE) = GetParam(aString(CONST_PART_SIZE), aStart(CONST_PART_SIZE), aEof(CONST_PART_SIZE))
      pData(CONST_PART_MODEL) = GetParam(aString(CONST_PART_MODEL), aStart(CONST_PART_MODEL), aEof(CONST_PART_MODEL))
      pData(CONST_REMARK) = GetParam(aString(CONST_REMARK), aStart(CONST_REMARK), aEof(CONST_REMARK))
      pData(CONST_STATUS) = GetParam(aString(CONST_STATUS), aStart(CONST_STATUS), aEof(CONST_STATUS))

      If pData(CONST_STATUS) = PART_STATUS_Y Then
         pData(CONST_OK) = PART_STATUS_DESC_Y
      ElseIf pData(CONST_STATUS) = PART_STATUS_P Then
         pData(CONST_OK) = PART_STATUS_DESC_Y & " (" & PART_STATUS_DESC_P & ")"
      ElseIf pData(CONST_STATUS) = PART_STATUS_N Then
         pData(CONST_OK) = PART_STATUS_DESC_N
      ElseIf pData(CONST_STATUS) = PART_STATUS_W Then
         pData(CONST_OK) = PART_STATUS_DESC_W
      End If
   
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   mCGridEx.Rebind
   
   SearchPart = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchPart")
   err.Raise gErrhandler.LastErrNo, "SearchPart", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"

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

'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call CenterForm(Me)
   If Trim$(m_MakeCode) <> "" Then
      txtMakeCode.Text = m_MakeCode
   End If
   
   If Trim$(mPartTypeCode) <> "" Then
      txtPartTypeCode.Text = mPartTypeCode
      txtPartTypeCode.Enabled = False
      Call GetPartType(mPartTypeName, mPartTypeCode)
      txtPartTypeName.Text = mPartTypeName
      txtPartTypeName.Enabled = False
   Else
      txtPartTypeCode.Text = ""
      txtPartTypeCode.Enabled = True
      txtPartTypeName.Text = ""
      txtPartTypeName.Enabled = True
   End If
   
   If Not mShowRegisterdPart Then
      chkUnregisterPart.Visible = False
   Else
      chkUnregisterPart.Visible = True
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set mLock = Nothing
   Set frmEMSS831 = Nothing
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
      If MyChooseClick Then
         m_blnChoose = True
         Unload Me
      End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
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
         If obj.Enabled = False Then
         ElseIf obj.name <> "txtPartTypeCode" Then
            obj.Text = ""
         Else
            If mPartTypeCode = "" Then
               obj.Text = ""
            End If
         End If
      End If
   Next obj
   Call GridRebind(0)
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub GridRebind(Item As Long)
On Error GoTo ErrHandle

   grdData.ItemCount = Item
   grdData.Rebind

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridRebind")
   err.Raise gErrhandler.LastErrNo, "GridRebind", gErrhandler.LastErrMsg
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่น", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อย่อหน่วยนับ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยงานผู้สร้าง", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignLeft)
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
   m_TotalWidth = 15

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)


   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = vbKeyReturn Then
      If MyChooseClick Then
         m_blnChoose = True
         KeyCode = 0
         Unload Me
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeName_Change()
On Error GoTo ErrHandle

mCArray.Clear
mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtMakeName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle

mCArray.Clear
mCGridEx.Rebind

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




Private Sub txtPartName_Change()
On Error GoTo ErrHandle

mCArray.Clear
mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPartName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_Change()
On Error GoTo ErrHandle

mCArray.Clear
mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPartCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtPartTypeName_Change()
On Error GoTo ErrHandle

mCArray.Clear
mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartTypeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartTypeName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPartTypeName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartTypeName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartTypeCode_Change()
On Error GoTo ErrHandle

mCArray.Clear
mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPartTypeCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtPartTypeCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPartTypeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

