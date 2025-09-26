VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS317a 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "เพิ่มข้อมูลการ Mapping น้ำมันหล่อลื่น"
   ClientHeight    =   5925
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   9915
   ForeColor       =   &H00000000&
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   9915
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   120
      TabIndex        =   8
      Top             =   5460
      Width           =   1230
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
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Caption         =   "รายการข้อมูลน้ำมันหล่อลื่น"
      ForeColor       =   &H00000000&
      Height          =   1275
      Left            =   70
      TabIndex        =   10
      Top             =   60
      Width           =   9720
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8100
         TabIndex        =   5
         Top             =   720
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8100
         TabIndex        =   4
         Top             =   330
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
         Left            =   1350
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
         Left            =   1350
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
         Left            =   3945
         TabIndex        =   1
         Top             =   360
         Width           =   3855
         _ExtentX        =   6800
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
         Left            =   3945
         TabIndex        =   3
         Top             =   720
         Width           =   3855
         _ExtentX        =   6800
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
      Begin VB.Label lblPartName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อพัสดุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3360
         TabIndex        =   16
         Top             =   780
         Width           =   510
      End
      Begin VB.Label lblMakeName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อยี่ห้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   3375
         TabIndex        =   15
         Top             =   420
         Width           =   495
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
      Begin VB.Label lblMakeCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   690
         TabIndex        =   13
         Top             =   420
         Width           =   585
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
         TabIndex        =   12
         Top             =   2325
         Width           =   990
      End
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   8580
      TabIndex        =   9
      Top             =   5445
      Width           =   1230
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
      ForeColorHeader =   0
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      GridLinesColor  =   8421504
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS317a.frx":0000
      FormatStyle(2)  =   "frmEMSS317a.frx":0138
      FormatStyle(3)  =   "frmEMSS317a.frx":01E8
      FormatStyle(4)  =   "frmEMSS317a.frx":029C
      FormatStyle(5)  =   "frmEMSS317a.frx":0350
      FormatStyle(6)  =   "frmEMSS317a.frx":0408
      FormatStyle(7)  =   "frmEMSS317a.frx":04E8
      ImageCount      =   0
      PrinterProperties=   "frmEMSS317a.frx":0508
   End
End
Attribute VB_Name = "frmEMSS317a"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS317a"
Private Const TITLE_NAME = "เพิ่มข้อมูลการ Mapping น้ำมันหล่อลื่น"
Private Const SCREEN_ID = "EMSS317a"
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

Private mCArray As CGrdArray
Private mCGridEX As CGridEX

'Service Variable
Private Const CONST_SERVICE_OPTION = "I"
Private mMakeCode As String
Private mMakeName As String
Private mPartCode As String
Private mPartName As String
Private mPetrolGradeID As String

Private mDotPos As Long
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
   
   Call initGrid
   
   cmdAdd.Enabled = False
   chkSelectAll.Enabled = False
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
   Set mCGridEX = Nothing
   Set mLock = Nothing
   Screen.MousePointer = vbDefault
   Set frmEMSS317a = Nothing
   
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
   
   If Not VAlidateData Then
      Call ClearGrid
      GoTo BEFORE_EXIT
   End If
   
   If Not SearchPetrolMap Then
      Call ClearGrid
      cmdAdd.Enabled = False
   Else
      If grdData.ItemCount > 0 Then
         chkSelectAll.Enabled = True
      Else
         chkSelectAll.Enabled = False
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearField
   Call ClearGrid
      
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not InsertPetrolMap Then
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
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
         mCArray.data(i, CONST_CHECKBOX) = 0
      Next i
      cmdAdd.Enabled = False
   Else
      For i = 1 To mCArray.ItemCount
         mCArray.data(i, CONST_CHECKBOX) = 1
      Next i
      cmdAdd.Enabled = True
   End If
   
   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkSelectAll_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo ErrHandle
   
   Dim currentData As String
   
   If grdData.COL <> CONST_MAP_QTY + 1 Then
      GoTo BEFORE_EXIT
   End If
   
   currentData = grdData.value(CONST_MAP_QTY + 1)
   
   If currentData = "" Then
      grdData.value(CONST_MAP_QTY + 1) = Format_Number(0, 1, True)
      mCArray.data(grdData.row, CONST_MAP_QTY) = Format_Number(0, 1, True)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_BeforeColEdit")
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
   
   If grdData.COL <> CONST_CHECKBOX + 1 And grdData.COL <> CONST_MAP_QTY + 1 Then
      Exit Sub
   End If
   
   Select Case grdData.COL
      Case CONST_CHECKBOX + 1
         mFlagChangeBySystem = True
         
         mCArray.data(grdData.row, CONST_CHECKBOX) = grdData.value(CONST_CHECKBOX + 1)
         
         checkAll = True
         checkAtLeastOne = False
         For i = 1 To mCArray.ItemCount
            If mCArray.data(i, CONST_CHECKBOX) = "0" Or mCArray.data(i, CONST_CHECKBOX) = "" Then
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
            cmdAdd.Enabled = True
         Else
            cmdAdd.Enabled = False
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

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   Dim currentData As String
   
    If grdData.COL <> CONST_MAP_QTY + 1 Then
      Exit Sub
   End If
   
   currentData = grdData.value(CONST_MAP_QTY + 1)
   mDotPos = InStr(currentData, ".")
   
   If KeyCode = vbKeyDelete Then
      If mDotPos <> 0 Then
         If grdData.SelStart = mDotPos - 1 And Len(currentData) > 16 Then
            grdData.value(CONST_MAP_QTY + 1) = Replace(currentData, ".", "..")
            grdData.SelStart = mDotPos - 1
         End If
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   
   Dim currentData As String
   
   If grdData.COL <> CONST_MAP_QTY + 1 Then
      Exit Sub
   End If
   
   If (KeyAscii < Asc("0") Or KeyAscii > Asc("9")) And KeyAscii <> Asc(".") And KeyAscii <> vbKeyBack Then
      KeyAscii = 0
      Exit Sub
   End If
   
   currentData = grdData.value(CONST_MAP_QTY + 1)
   mDotPos = InStr(currentData, ".")
   
   If mDotPos <> 0 Then
      If KeyAscii = vbKeyBack Then
         If grdData.SelStart = mDotPos And Len(currentData) > 16 Then
            KeyAscii = 0
            Exit Sub
         End If
      ElseIf KeyAscii = vbKeyDelete Then
         KeyAscii = 0
         Exit Sub
      ElseIf KeyAscii = Asc(".") Then
         KeyAscii = 0
         Exit Sub
      ElseIf grdData.SelStart < mDotPos And mDotPos > 16 Then
         KeyAscii = 0
         Exit Sub
      ElseIf grdData.SelStart >= mDotPos And Len(currentData) - mDotPos = 1 Then
         KeyAscii = 0
         Exit Sub
      End If
   Else
      If KeyAscii = vbKeyBack Then
         Exit Sub
      ElseIf Len(currentData) = 16 And KeyAscii <> Asc(".") Then
         KeyAscii = 0
         Exit Sub
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub initGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexCheckBox, jgexEditCheckBox, "", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "MAKE_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อยี่ห้อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PART_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_NAME", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขนาด", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PETROL_GRADE_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "จำนวนตามหน่วยนับของชนิดน้ำมัน", 5, jgexAlignRight)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 480)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
     
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   grdData.ColumnAutoResize = True
   grdData.AllowEdit = True
   
   grdData.FormatStyles.Add("GrdExColor").BackColor = &HD1F1F0
   grdData.Columns(CONST_MAP_QTY + 1).CellStyle = "GrdExColor"
   grdData.Columns(CONST_MAP_QTY + 1).Format = "###############0.00"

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
   mCGridEX.Rebind
   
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
   
   aString(CONST_CHECKBOX) = 0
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
      pData(CONST_MAP_QTY) = GetParam(aString(CONST_MAP_QTY), aStart(CONST_MAP_QTY), aEof(CONST_MAP_QTY))

      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
   
   Next i
   
   mCGridEX.Rebind
   
   SearchPetrolMap = True


BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchPetrolGrade")
   err.Raise gErrhandler.LastErrNo, "ListPetrolGrade", gErrhandler.LastErrMsg
End Function

Private Function InsertPetrolMap() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim i As Long
   Dim RowCount As Long

   InsertPetrolMap = False
   
   strServiceName = "E3_InsPetrolMap"
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "PETROL_GRADE_ID", mPetrolGradeID) Then
      GoTo BEFORE_EXIT:
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUser.UserName) Then
      GoTo BEFORE_EXIT:
   End If
   
   RowCount = 0
   For i = 1 To mCArray.ItemCount
      If mCArray.data(i, CONST_CHECKBOX) <> 0 Then
         If mCArray.data(i, CONST_MAP_QTY) = "" Then
            Call MsgBox(GetMsg(Missing_Data, "จำนวน"), vbExclamation, MSG_TITLE_EXCLAMATION)
            If grdData.Enabled Then
               grdData.SetFocus
               grdData.row = i
               grdData.COL = 0
               grdData.COL = CONST_MAP_QTY + 1
            End If
            GoTo BEFORE_EXIT
         ElseIf CDbl(mCArray.data(i, CONST_MAP_QTY)) = 0 Then
            Call MsgBox(GetMsg(Invalid_Data, "จำนวน"), vbExclamation, MSG_TITLE_EXCLAMATION)
            If grdData.Enabled Then
               grdData.SetFocus
               grdData.row = i
               grdData.COL = 0
               grdData.COL = CONST_MAP_QTY + 1
            End If
            GoTo BEFORE_EXIT
         End If
         If Not SASDAddVar_Array(gSASc, pSASD, "PART_ID", mCArray.data(i, CONST_PART_ID), RowCount) Then GoTo BEFORE_EXIT
         If Not SASDAddVar_Array(gSASc, pSASD, "MAP_QTY", Format_Number(mCArray.data(i, CONST_MAP_QTY), 1, False), RowCount) Then GoTo BEFORE_EXIT
         RowCount = RowCount + 1
      End If
   Next i
   
   If Not SASDAddVar(gSASc, pSASD, "ROW_COUNT", CStr(RowCount)) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, strServiceName, pSASD, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   InsertPetrolMap = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertPetrolMap")
   err.Raise gErrhandler.LastErrNo, "InsertPetrolMap", gErrhandler.LastErrMsg
End Function

Private Function VAlidateData() As Boolean
On Error GoTo ErrHandle

   Dim obj As control

   VAlidateData = False

   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         If Len(Trim$(obj.Text)) > 0 Then
            VAlidateData = True
         End If
      End If
   Next
   
   If VAlidateData = False Then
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
      ElseIf TypeOf obj Is CheckBox Then
         obj.value = 0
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
   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                                Property                                                 ##
'###############################################

Public Property Let SetPetrolGradeID(ID As String)
   mPetrolGradeID = ID
End Property

Public Property Get GetResultSuccess()
   GetResultSuccess = mResult
End Property

