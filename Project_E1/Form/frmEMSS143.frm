VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS143 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลตำแหน่งเจ้าหน้าที่"
   ClientHeight    =   6180
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7665
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6180
   ScaleWidth      =   7665
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงือนไขการค้นหา"
      Height          =   1305
      Left            =   120
      TabIndex        =   3
      Top             =   0
      Width           =   7455
      Begin EMS.SmartTextBox txtPositionName 
         Height          =   315
         Left            =   1710
         TabIndex        =   7
         Top             =   600
         Width           =   4110
         _ExtentX        =   7250
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxLength       =   100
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
      Begin EMS.SmartTextBox txtPositionCode 
         Height          =   315
         Left            =   1710
         TabIndex        =   6
         Top             =   240
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   315
         Left            =   6240
         TabIndex        =   5
         Top             =   600
         Width           =   1095
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   315
         Left            =   6240
         TabIndex        =   4
         Top             =   240
         Width           =   1095
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   420
         TabIndex        =   11
         Top             =   1020
         Width           =   915
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "กรณีที่ค้นหาตำแหน่งไม่พบ ให้ทำการเพิ่มข้อมูลตำแหน่ง ที่หน้าจอข้อมูลตำแหน่งก่อน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1470
         TabIndex        =   10
         Top             =   1020
         Width           =   5745
      End
      Begin VB.Label lblPositionName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   840
         TabIndex        =   9
         Top             =   600
         Width           =   795
      End
      Begin VB.Label lblPositionCode 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสตำแหน่ง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   720
         TabIndex        =   8
         Top             =   240
         Width           =   915
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   6360
      TabIndex        =   1
      Top             =   5760
      Width           =   1230
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   5760
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4335
      Left            =   120
      TabIndex        =   2
      Top             =   1320
      Width           =   7455
      _ExtentX        =   13150
      _ExtentY        =   7646
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      ItemCount       =   0
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS143.frx":0000
      FormatStyle(2)  =   "frmEMSS143.frx":015C
      FormatStyle(3)  =   "frmEMSS143.frx":020C
      FormatStyle(4)  =   "frmEMSS143.frx":02C0
      FormatStyle(5)  =   "frmEMSS143.frx":0398
      FormatStyle(6)  =   "frmEMSS143.frx":0450
      ImageCount      =   0
      PrinterProperties=   "frmEMSS143.frx":0530
   End
End
Attribute VB_Name = "frmEMSS143"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME As String = "ค้นหาตำแหน่งเจ้าหน้าที่"
Private Const SCREEN_ID As String = "EMSS143"
Private Const MODULE_NAME As String = "frmEMSS143"

Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private PosCode As String
Private PosName As String
Private PosStatus As String

Private Const CONST_COL_COUNT = 8

Private Enum COL
   Position_Code = 0
   Position_Name
   detail
   Status_Active
   Create_User
   Create_Date
   Update_User
   Update_Date
End Enum

Public Property Get PositionCode() As String
   PositionCode = PosCode
End Property

Public Property Get PositionName() As String
   PositionName = PosName
End Property

Public Property Get PositionStatus() As String
   PositionStatus = PosStatus
End Property

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   
   If (Trim$(txtPositionCode.Text) = "") And (Trim$(txtPositionName.Text) = "") Then
      Call GetResMsg(0, GetMsg(Missing_Data, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

'==================================== SUB PROGRAM ==============================

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสตำแหน่ง", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อตำแหน่ง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 5, jgexAlignLeft)

   m_TotalWidth = 11
    
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 50)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long '
   Dim index As Long
   Dim PosCode As String
   Dim PosCodeFlag As String
   Dim PosName As String
   Dim PosNameFlag As String
   
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_PositionCode As String
   Dim out_PositionName As String
   Dim out_Remark As String
   Dim out_Status As String
   Dim out_CreateUser As String
   Dim out_CreateDate As String
   Dim out_UpdateUser As String
   Dim out_UpdateDate As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_PositionCode As Long
   Dim lng_PositionName As Long
   Dim lng_Remark As Long
   Dim lng_Status As Long
   Dim lng_CreateUser As Long
   Dim lng_CreateDate As Long
   Dim lng_UpdateUser As Long
   Dim lng_UpdateDate As Long
   Dim blnEOF As Boolean
   
   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   PosCode = ReplaceStarWithPercent(Trim$(txtPositionCode.Text), PosCodeFlag)
   PosName = ReplaceStarWithPercent(Trim$(txtPositionName.Text), PosNameFlag)
   
   If Not SASDAddVar(gSaSc, pSASD, "POS_CODE", PosCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POS_CODE_FLAG", PosCodeFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POS_NAME", PosName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POS_NAME_FLAG", PosNameFlag) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "E1_LstPosition", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   out_PositionCode = SASDGetValue(gSaSc, rcode, "POS_CODE")
   out_PositionName = SASDGetValue(gSaSc, rcode, "POS_NAME")
   out_Remark = SASDGetValue(gSaSc, rcode, "REMARK")
   out_Status = SASDGetValue(gSaSc, rcode, "STATUS")
   out_CreateUser = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   out_CreateDate = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   out_UpdateUser = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   out_UpdateDate = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   lng_PositionCode = 1
   lng_PositionName = 1
   lng_Remark = 1
   lng_Status = 1
   lng_CreateUser = 1
   lng_CreateDate = 1
   lng_UpdateUser = 1
   lng_UpdateDate = 1
   index = 1
   For i = 0 To Rowcount - 1
      pData(COL.Position_Code) = Trim$(GetParam(out_PositionCode, lng_PositionCode, blnEOF))
      pData(COL.Position_Name) = Trim$(GetParam(out_PositionName, lng_PositionName, blnEOF))
      pData(COL.detail) = Trim$(GetParam(out_Remark, lng_Remark, blnEOF))
      

   
      pData(COL.Create_User) = Trim$(GetParam(out_CreateUser, lng_CreateUser, blnEOF))
      pData(COL.Create_Date) = modDate.ThaiDate(Trim$(GetParam(out_CreateDate, lng_CreateDate, blnEOF)))
      pData(COL.Update_User) = Trim$(GetParam(out_UpdateUser, lng_UpdateUser, blnEOF))
      pData(COL.Update_Date) = modDate.ThaiDate(Trim$(GetParam(out_UpdateDate, lng_UpdateDate, blnEOF)))
      pData(COL.Status_Active) = Trim$(GetParam(out_Status, lng_Status, blnEOF))
      If pData(COL.Status_Active) = ACTIVE_CODE Then
         pData(COL.Status_Active) = ACTIVE_NAME
         mCArray.Add pData
      Else
         pData(COL.Status_Active) = CANCEL_NAME
      End If
      
   Next i
   
   mCGridEx.Rebind
   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'================================== EVENT ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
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

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS143 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         PosCode = mCArray(grdData.row, COL.Position_Code)
         PosName = mCArray(grdData.row, COL.Position_Name)
         PosStatus = mCArray(grdData.row, COL.Status_Active)
      End If
   End If

   Unload Me
   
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

'======================================= Button ================================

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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
   Next obj
   
   mCArray.Clear
   mCGridEx.Rebind
      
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   If Not ValidateData Then GoTo BEFORE_EXIT
   Call LoadData
   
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

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         PosCode = mCArray(grdData.row, COL.Position_Code)
         PosName = mCArray(grdData.row, COL.Position_Name)
         PosStatus = mCArray(grdData.row, COL.Status_Active)
      End If
   End If

   Unload Me
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
