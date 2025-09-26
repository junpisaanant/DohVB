VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS143 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลทะเบียนรายชื่อเจ้าหน้าที่ [frmACCS143]"
   ClientHeight    =   5625
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8205
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5625
   ScaleWidth      =   8205
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7080
      TabIndex        =   18
      Top             =   5160
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงือนไขการค้นหา"
      Height          =   1335
      Left            =   0
      TabIndex        =   7
      Top             =   0
      Width           =   8175
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   315
         Left            =   6960
         TabIndex        =   11
         Top             =   600
         Width           =   1095
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   315
         Left            =   6960
         TabIndex        =   10
         Top             =   240
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtName 
         Height          =   315
         Left            =   1200
         TabIndex        =   8
         Top             =   960
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin EMS.SmartTextBox txtPosition_Code 
         Height          =   315
         Left            =   1200
         TabIndex        =   9
         Top             =   240
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   4210752
         DisableForeColor=   16777215
         InputStyle      =   1
         MaxLength       =   3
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
      Begin EMS.SmartTextBox txtSurname 
         Height          =   315
         Left            =   4200
         TabIndex        =   12
         Top             =   960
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
      Begin EMS.SmartTextBox txtPositionName 
         Height          =   315
         Left            =   1200
         TabIndex        =   13
         Top             =   600
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.Label lblPositionID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "นามสกุล"
         Height          =   255
         Left            =   3120
         TabIndex        =   17
         Top             =   960
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อ"
         Height          =   255
         Left            =   120
         TabIndex        =   16
         Top             =   960
         Width           =   975
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสตำแหน่ง"
         Height          =   255
         Left            =   120
         TabIndex        =   15
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อตำแหน่ง"
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   600
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   0
      TabIndex        =   6
      Top             =   5160
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   255
      Left            =   0
      TabIndex        =   0
      Top             =   1320
      Width           =   8175
      Begin VB.OptionButton optServent_King 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ข้าราชการ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1335
         TabIndex        =   4
         Top             =   0
         Value           =   -1  'True
         Width           =   1080
      End
      Begin VB.OptionButton optServent_Kind_Officer 
         BackColor       =   &H00FFFFFF&
         Caption         =   "พนักงานข้าราชการ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2415
         TabIndex        =   3
         Top             =   0
         Width           =   1815
      End
      Begin VB.OptionButton optStaff_Full_Time 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลูกจ้างประจำ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4215
         TabIndex        =   2
         Top             =   0
         Width           =   1320
      End
      Begin VB.OptionButton optStaff_Part_Time 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ลูกจ้างชั่วคราว"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   5580
         TabIndex        =   1
         Top             =   0
         Width           =   1500
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3495
      Left            =   0
      TabIndex        =   5
      Top             =   1560
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   6165
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      ReadOnly        =   -1  'True
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   4
      Column(1)       =   "frmACCS143.frx":0000
      Column(2)       =   "frmACCS143.frx":010C
      Column(3)       =   "frmACCS143.frx":0214
      Column(4)       =   "frmACCS143.frx":02F8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmACCS143.frx":03E0
      FormatStyle(2)  =   "frmACCS143.frx":053C
      FormatStyle(3)  =   "frmACCS143.frx":05EC
      FormatStyle(4)  =   "frmACCS143.frx":06A0
      FormatStyle(5)  =   "frmACCS143.frx":0778
      FormatStyle(6)  =   "frmACCS143.frx":0830
      ImageCount      =   0
      PrinterProperties=   "frmACCS143.frx":0910
   End
End
Attribute VB_Name = "frmACCS143"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS143"
Private Const SCREEN_ID = "ACCS143"
Private Const TITLE_NAME = "ข้อมูลทะเบียนรายชื่อเจ้าหน้าที่"

Private Const CONST_POSITION_CODE = 0
Private Const CONST_POSITION_NAME = 1
Private Const CONST_CODE = 2
Private Const CONST_NAME = 3
Private Const CONST_SURNAME = 4

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private m_Cancel As Boolean
Private positionCode As String
Private positionName As String
Private officerId As String
Private code As String
Private empName As String
Private surName As String

Private Const CONST_COL_COUNT = 8

Private Enum COL
   POS_CODE
   POS_NAME
   CARD_ID
   FIRST_NAME
   LAST_NAME
   TITLE_NAME_COL
   OFFICER_TYPE
   OFFICER_ID
End Enum


Public Property Get gPositionCode() As String
   gPositionCode = positionCode
End Property
Public Property Get gPositionName() As String
   gPositionName = positionName
End Property
Public Property Get gCode() As String
   gCode = code
End Property
Public Property Get gName() As String
   gName = empName
End Property
Public Property Get gSurName() As String
   gSurName = surName
End Property

Public Property Get gOfficerId() As String
   gOfficerId = officerId
End Property

Public Property Get SelectCancel() As Boolean
      SelectCancel = m_Cancel
End Property

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   mCArray.Clear
   mCGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdClear_Click", gErrhandler.LastErrMsg

End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   m_Cancel = True
   Unload Me

ฺBEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   positionCode = Trim$(mCArray.Data(grdData.RowIndex(grdData.row), CONST_POSITION_CODE))
   positionName = Trim$(mCArray.Data(grdData.RowIndex(grdData.row), CONST_POSITION_NAME))
   code = Trim$(mCArray.Data(grdData.RowIndex(grdData.row), CONST_CODE))
   empName = Trim$(mCArray.Data(grdData.RowIndex(grdData.row), CONST_NAME))
   surName = Trim$(mCArray.Data(grdData.RowIndex(grdData.row), CONST_SURNAME))
   officerId = Trim$(mCArray.Data(grdData.RowIndex(grdData.row), COL.OFFICER_ID))
   m_Cancel = False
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
Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call initGrid
'   Call LoadData
   Call modUtil.InitForm_Style(Me, True)
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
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
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long
   Dim pCode As String

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_CardID As String
   Dim out_TitleName As String
   Dim out_FirstName As String
   Dim out_LastName As String
   Dim out_PosCode As String
   Dim out_PosName As String
   Dim out_OfficerType As String
   Dim out_OfficerId As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_CardID As Long
   Dim lng_TitleName As Long
   Dim lng_FirstName As Long
   Dim lng_LastName As Long
   Dim lng_PosCode As Long
   Dim lng_PosName As Long
   Dim lng_OfficerType As Long
   Dim lng_OfficerId As Long
   
   Dim blnEOF As Boolean

   LoadData = False

   mCArray.Clear
   mCGridEX.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FIRST_NAME", Trim$(txtName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LAST_NAME", Trim$(txtSurname.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POS_CODE", Trim$(txtPosition_Code.Text)) Then GoTo BEFORE_EXIT
   If optServent_King.Value Then
      If Not SASDAddVar(gSaSc, pSASD, "OFFICER_TYPE", "G") Then GoTo BEFORE_EXIT
   ElseIf optServent_Kind_Officer.Value Then
      If Not SASDAddVar(gSaSc, pSASD, "OFFICER_TYPE", "C") Then GoTo BEFORE_EXIT
   ElseIf optStaff_Full_Time.Value Then
      If Not SASDAddVar(gSaSc, pSASD, "OFFICER_TYPE", "E") Then GoTo BEFORE_EXIT
   ElseIf optStaff_Part_Time.Value Then
      If Not SASDAddVar(gSaSc, pSASD, "OFFICER_TYPE", "T") Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "E1_SrhOfficer", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_CardID = SASDGetValue(gSaSc, rcode, "CARD_ID")
   out_TitleName = SASDGetValue(gSaSc, rcode, "TITLE_NAME")
   out_FirstName = SASDGetValue(gSaSc, rcode, "FIRST_NAME")
   out_LastName = SASDGetValue(gSaSc, rcode, "LAST_NAME")
   out_PosCode = SASDGetValue(gSaSc, rcode, "POS_CODE")
   out_PosName = SASDGetValue(gSaSc, rcode, "POS_NAME")
   out_OfficerType = SASDGetValue(gSaSc, rcode, "OFFICER_TYPE")
   out_OfficerId = SASDGetValue(gSaSc, rcode, "OFFICER_ID")
   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   lng_CardID = 1
   lng_TitleName = 1
   lng_FirstName = 1
   lng_LastName = 1
   lng_PosCode = 1
   lng_PosName = 1
   lng_OfficerType = 1
   lng_OfficerId = 1

   For i = 0 To Rowcount - 1
      pData(COL.POS_CODE) = Trim$(GetParam(out_PosCode, lng_PosCode, blnEOF))
      pData(COL.POS_NAME) = Trim$(GetParam(out_PosName, lng_PosName, blnEOF))
      pData(COL.CARD_ID) = FormatCardId(GetParam(out_CardID, lng_CardID, blnEOF))
      pData(COL.FIRST_NAME) = Trim$(GetParam(out_FirstName, lng_FirstName, blnEOF))
      pData(COL.LAST_NAME) = Trim$(GetParam(out_LastName, lng_LastName, blnEOF))
      pData(COL.TITLE_NAME_COL) = Trim$(GetParam(out_TitleName, lng_TitleName, blnEOF))
      pData(COL.OFFICER_TYPE) = Trim$(GetParam(out_OfficerType, lng_OfficerType, blnEOF))
      pData(COL.OFFICER_ID) = Trim$(GetParam(out_OfficerId, lng_OfficerId, blnEOF))
      mCArray.Add pData
   Next i


   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
      
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสตำแหน่ง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อตำแหน่ง", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขบัตรประจำตัวประชาชน", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "นามสกุล", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คำนำหน้า", 1, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเจ้าหน้าที่", 1, jgexAlignLeft)
  
   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 460)

   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
'   Call mCGridEX.Rebind
'   mCGridEX.ColumnFormat(CONST_POSITION_CODE + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_POSITION_NAME + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_CODE + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_NAME + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_SURNAME + 1) = cfNone
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
   grdData.Columns(6).Visible = False
   grdData.Columns(7).Visible = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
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
Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   positionCode = Trim$(mCArray.Data(grdData.RowIndex(grdData.row), CONST_POSITION_CODE))
   positionName = Trim$(mCArray.Data(grdData.RowIndex(grdData.row), CONST_POSITION_NAME))
   code = Trim$(mCArray.Data(grdData.RowIndex(grdData.row), CONST_CODE))
   empName = Trim$(mCArray.Data(grdData.RowIndex(grdData.row), CONST_NAME))
   surName = Trim$(mCArray.Data(grdData.RowIndex(grdData.row), CONST_SURNAME))
   officerId = Trim$(mCArray.Data(grdData.RowIndex(grdData.row), COL.OFFICER_ID))
   m_Cancel = False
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

'   If Not ValidateData Then GoTo BEFORE_EXIT
'   Call initGrid
   If Not LoadData Then
      mCArray.Clear
      mCGridEX.Rebind
      cmdSelect.enabled = False
      mLock.UnlockUI
      txtPosition_Code.SetFocus
      GoTo BEFORE_EXIT
   End If
   cmdSelect.enabled = True
   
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

Private Sub txtName_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtPosition_Code_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_Code_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub


Private Sub txtPositionName_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPositionName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub txtSurname_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEX.Rebind


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSurname_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

