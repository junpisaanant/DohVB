VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS317b 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ลบข้อมูลการ Mapping น้ำมันหล่อลื่น"
   ClientHeight    =   5925
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   9915
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   9915
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8580
      TabIndex        =   10
      Top             =   5445
      Width           =   1230
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   90
      TabIndex        =   9
      Top             =   5430
      Width           =   1230
   End
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Caption         =   "รายการข้อมูลน้ำมันหล่อลื่น"
      ForeColor       =   &H00000000&
      Height          =   1275
      Left            =   75
      TabIndex        =   8
      Top             =   60
      Width           =   9720
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8100
         TabIndex        =   4
         Top             =   330
         Width           =   1335
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8100
         TabIndex        =   5
         Top             =   690
         Width           =   1335
      End
      Begin EMS.SmartTextBox txt05 
         Height          =   315
         Left            =   2130
         TabIndex        =   11
         Top             =   2265
         Width           =   4215
         _ExtentX        =   7435
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtMakeCode 
         Height          =   315
         Left            =   1320
         TabIndex        =   0
         Top             =   360
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   5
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
      Begin EMS.SmartTextBox txtPartCode 
         Height          =   315
         Left            =   1320
         TabIndex        =   2
         Top             =   720
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   20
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
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   4035
         TabIndex        =   1
         Top             =   360
         Width           =   3675
         _ExtentX        =   6482
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtPartName 
         Height          =   315
         Left            =   4035
         TabIndex        =   3
         Top             =   720
         Width           =   3675
         _ExtentX        =   6482
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ขนาด/ลักษณะ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Index           =   4
         Left            =   960
         TabIndex        =   16
         Top             =   2325
         Width           =   990
      End
      Begin VB.Label lblMakeCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   675
         TabIndex        =   15
         Top             =   420
         Width           =   585
      End
      Begin VB.Label lblPartCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   315
         TabIndex        =   14
         Top             =   780
         Width           =   960
      End
      Begin VB.Label lblMakeName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อยี่ห้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3450
         TabIndex        =   13
         Top             =   420
         Width           =   495
      End
      Begin VB.Label lblPartName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3450
         TabIndex        =   12
         Top             =   780
         Width           =   510
      End
   End
   Begin VB.CheckBox chkSelectAll 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เลือกทั้งหมด"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   480
      TabIndex        =   6
      Top             =   1440
      Width           =   1575
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3660
      Left            =   60
      TabIndex        =   7
      Top             =   1680
      Width           =   9735
      _ExtentX        =   17171
      _ExtentY        =   6456
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      ForeColorInfoText=   8421504
      BackColorInfoText=   14737632
      ForeColorHeader =   0
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      BackColorGBBox  =   8421504
      BackColorHeader =   14737632
      RowHeaders      =   -1  'True
      DataMode        =   99
      GridLinesColor  =   8421504
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS317b.frx":0000
      FormatStyle(2)  =   "frmEMSS317b.frx":0138
      FormatStyle(3)  =   "frmEMSS317b.frx":01E8
      FormatStyle(4)  =   "frmEMSS317b.frx":029C
      FormatStyle(5)  =   "frmEMSS317b.frx":0350
      FormatStyle(6)  =   "frmEMSS317b.frx":0408
      FormatStyle(7)  =   "frmEMSS317b.frx":04E8
      ImageCount      =   0
      PrinterProperties=   "frmEMSS317b.frx":0508
   End
End
Attribute VB_Name = "frmEMSS317b"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS317b"
Private Const TITLE_NAME = "ลบข้อมูลการ Mapping น้ำมันหล่อลื่น"
Private Const SCREEN_ID = "EMSS317b"
Private Const CONST_COL_COUNT = 14

Private Const CONST_CHECKBOX = 0
Private Const CONST_MAKE_ID = 1
Private Const CONST_MAKE_CODE = 2
Private Const CONST_MAKE_NAME = 3
Private Const CONST_PART_ID = 4
Private Const CONST_PART_CODE = 5
Private Const CONST_PART_NAME = 6
Private Const CONST_UNIT_ID = 7
Private Const CONST_UNIT_CODE = 8
Private Const CONST_UNIT_SHORT_NAME = 9
Private Const CONST_UNIT_NAME = 10
Private Const CONST_PART_SIZE = 11
Private Const CONST_PETROL_GRADE_ID = 12
Private Const CONST_MAP_QTY = 13

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

'Service Variable
Private Const CONST_SERVICE_OPTION = "D"
Private mPetrolGradeID As String
Private mMakeCode As String
Private mMakeName As String
Private mPartCode As String
Private mPartName As String

Private mFlagChangeBySystem As Boolean
Private mResult As Boolean

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Call InitForm_Style(Me, True, True)

   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Call InitGrid
   cmdDelete.enabled = False
   chkSelectAll.enabled = False
   chkSelectAll.value = 0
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
   Set mLock = Nothing
   Screen.MousePointer = vbDefault
   Set frmEMSS317b = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData Then
      Call ClearGrid
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchPetrolMap Then
      Call ClearGrid
      cmdDelete.enabled = False
   Else
      If grdData.ItemCount > 0 Then
         chkSelectAll.enabled = True
      Else
         chkSelectAll.enabled = False
         chkSelectAll.value = 0
      End If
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Call ClearField
   Call ClearGrid
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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

   If Not DeletePetrolMap Then
      mResult = False
      GoTo BEFORE_EXIT
   End If
   
   mResult = True
   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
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

'###############################################
'##                                         Common Event                                           ##
'###############################################

Private Sub chkSelectAll_Click()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   If mFlagChangeBySystem Then
      Exit Sub
   End If
   
   If chkSelectAll.value = 0 Then
      For i = 1 To mCArray.ItemCount
         mCArray.Data(i, CONST_CHECKBOX) = 0
      Next i
      cmdDelete.enabled = False
   Else
      For i = 1 To mCArray.ItemCount
         mCArray.Data(i, CONST_CHECKBOX) = 1
      Next i
      cmdDelete.enabled = True
   End If
   
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkSelectAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Change()
On Error GoTo ErrHandle
   
   Dim i As Integer
   Dim checkAll As Boolean
   Dim checkAtLeastOne As Boolean
   
   If grdData.col <> CONST_CHECKBOX + 1 Then
      Exit Sub
   End If
   
   Select Case grdData.col
      Case CONST_CHECKBOX + 1
         mFlagChangeBySystem = True
         
         mCArray.Data(grdData.row, CONST_CHECKBOX) = grdData.value(CONST_CHECKBOX + 1)
         
         checkAll = True
         checkAtLeastOne = False
         For i = 1 To mCArray.ItemCount
            If mCArray.Data(i, CONST_CHECKBOX) = "0" Or mCArray.Data(i, CONST_CHECKBOX) = "" Then
               checkAll = False
            Else
               checkAtLeastOne = True
            End If
         Next i
         
         If checkAll Then
            chkSelectAll.value = 1
         Else
            chkSelectAll.value = 0
         End If
         
         If checkAtLeastOne Then
            cmdDelete.enabled = True
         Else
            cmdDelete.enabled = False
         End If

   End Select
   
BEFORE_EXIT:
   If mFlagChangeBySystem Then
      mFlagChangeBySystem = False
   End If
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitGrid()
On Error GoTo ErrHandle
   Dim i As Long
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_NAME", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขนาด", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_GRADE_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 5, jgexAlignRight)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   Call mCGridEx.Rebind
     
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.ColumnAutoResize = True
   grdData.AllowEdit = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function SearchPetrolMap() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim j As Long
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean
   Dim strLike As String
   Dim strT As String
   Dim strD As String

   SearchPetrolMap = False
   
   strServiceName = "E3_SrhPetrolMap"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   mMakeCode = txtMakeCode.Text
   mMakeName = txtMakeName.Text
   mPartCode = txtPartCode.Text
   mPartName = txtPartName.Text
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   'Add Var
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", CONST_SERVICE_OPTION) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_ID", mPetrolGradeID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "MAKE_CODE", mMakeCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "MAKE_NAME", mMakeName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_CODE", mPartCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PART_NAME", mPartName) Then
      GoTo BEFORE_EXIT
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
   
   aString(CONST_CHECKBOX) = "0"
   aString(CONST_PART_ID) = SASDGetValue(gSASc, lngSout, "PART_ID")
   aString(CONST_PART_CODE) = SASDGetValue(gSASc, lngSout, "PART_CODE")
   aString(CONST_PART_NAME) = SASDGetValue(gSASc, lngSout, "PART_NAME")
   aString(CONST_MAKE_ID) = SASDGetValue(gSASc, lngSout, "MAKE_ID")
   aString(CONST_MAKE_CODE) = SASDGetValue(gSASc, lngSout, "MAKE_CODE")
   aString(CONST_MAKE_NAME) = SASDGetValue(gSASc, lngSout, "MAKE_NAME")
   aString(CONST_UNIT_ID) = SASDGetValue(gSASc, lngSout, "UNIT_ID")
   aString(CONST_UNIT_CODE) = SASDGetValue(gSASc, lngSout, "UNIT_CODE")
   aString(CONST_UNIT_SHORT_NAME) = SASDGetValue(gSASc, lngSout, "UNIT_SHORT_NAME")
   aString(CONST_UNIT_NAME) = SASDGetValue(gSASc, lngSout, "UNIT_NAME")
   aString(CONST_PART_SIZE) = SASDGetValue(gSASc, lngSout, "PART_SIZE")
   aString(CONST_PETROL_GRADE_ID) = SASDGetValue(gSASc, lngSout, "PETROL_GRADE_ID")
   aString(CONST_MAP_QTY) = SASDGetValue(gSASc, lngSout, "MAP_QTY")

   
   For i = 0 To lngRowCount - 1
   
      pData(CONST_CHECKBOX) = 0
      pData(CONST_MAKE_ID) = GetParam(aString(CONST_MAKE_ID), aStart(CONST_MAKE_ID), aEof(CONST_MAKE_ID))
      pData(CONST_MAKE_CODE) = GetParam(aString(CONST_MAKE_CODE), aStart(CONST_MAKE_CODE), aEof(CONST_MAKE_CODE))
      pData(CONST_MAKE_NAME) = GetParam(aString(CONST_MAKE_NAME), aStart(CONST_MAKE_NAME), aEof(CONST_MAKE_NAME))
      pData(CONST_PART_ID) = GetParam(aString(CONST_PART_ID), aStart(CONST_PART_ID), aEof(CONST_PART_ID))
      pData(CONST_PART_CODE) = GetParam(aString(CONST_PART_CODE), aStart(CONST_PART_CODE), aEof(CONST_PART_CODE))
      pData(CONST_PART_NAME) = GetParam(aString(CONST_PART_NAME), aStart(CONST_PART_NAME), aEof(CONST_PART_NAME))
      pData(CONST_UNIT_ID) = GetParam(aString(CONST_UNIT_ID), aStart(CONST_UNIT_ID), aEof(CONST_UNIT_ID))
      pData(CONST_UNIT_CODE) = GetParam(aString(CONST_UNIT_CODE), aStart(CONST_UNIT_CODE), aEof(CONST_UNIT_CODE))
      pData(CONST_UNIT_SHORT_NAME) = GetParam(aString(CONST_UNIT_SHORT_NAME), aStart(CONST_UNIT_SHORT_NAME), aEof(CONST_UNIT_SHORT_NAME))
      pData(CONST_UNIT_NAME) = GetParam(aString(CONST_UNIT_NAME), aStart(CONST_UNIT_NAME), aEof(CONST_UNIT_NAME))
      pData(CONST_PART_SIZE) = GetParam(aString(CONST_PART_SIZE), aStart(CONST_PART_SIZE), aEof(CONST_PART_SIZE))
      pData(CONST_PETROL_GRADE_ID) = GetParam(aString(CONST_PETROL_GRADE_ID), aStart(CONST_PETROL_GRADE_ID), aEof(CONST_PETROL_GRADE_ID))
      pData(CONST_MAP_QTY) = Format_Number(GetParam(aString(CONST_MAP_QTY), aStart(CONST_MAP_QTY), aEof(CONST_MAP_QTY)), 1, True)

      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   
   Next i
   
   mCGridEx.Rebind
   
   SearchPetrolMap = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchPetrolGrade")
   err.Raise gErrhandler.LastErrNo, "ListPetrolGrade", gErrhandler.LastErrMsg
End Function

Private Function DeletePetrolMap() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim i As Long
   Dim Rowcount As Long

   DeletePetrolMap = False
   
   strServiceName = "E3_DelPetrolMap"
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "PETROL_GRADE_ID", mPetrolGradeID) Then
      GoTo BEFORE_EXIT:
   End If
   
   Rowcount = 0
   For i = 1 To mCArray.ItemCount
      If mCArray.Data(i, CONST_CHECKBOX) <> 0 Then
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_ID", mCArray.Data(i, CONST_PART_ID), Rowcount) Then GoTo BEFORE_EXIT
         Rowcount = Rowcount + 1
      End If
   Next i
   
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", CStr(Rowcount)) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not CallService(gSASc, strServiceName, pSASD, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeletePetrolMap = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeletePetrolMap")
   err.Raise gErrhandler.LastErrNo, "DeletePetrolMap", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   Dim obj As control

   ValidateData = False

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If Len(Trim$(obj.Text)) > 0 Then
            ValidateData = True
         End If
      End If
   Next
   
   If ValidateData = False Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                                Property                                                 ##
'###############################################

Public Property Let SetPetrolGradeID(id As String)
   mPetrolGradeID = id
End Property

Public Property Get GetResultSuccess()
   GetResultSuccess = mResult
End Property
