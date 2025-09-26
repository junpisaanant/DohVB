VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS143_2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5610
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8400
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5610
   ScaleWidth      =   8400
   StartUpPosition =   1  'CenterOwner
   Begin GridEX20.GridEX grdData 
      Height          =   4050
      Left            =   135
      TabIndex        =   6
      Top             =   1050
      Width           =   8175
      _ExtentX        =   14420
      _ExtentY        =   7144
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
      Column(1)       =   "frmEMSS143_2.frx":0000
      Column(2)       =   "frmEMSS143_2.frx":010C
      Column(3)       =   "frmEMSS143_2.frx":0214
      Column(4)       =   "frmEMSS143_2.frx":02F8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS143_2.frx":03E0
      FormatStyle(2)  =   "frmEMSS143_2.frx":053C
      FormatStyle(3)  =   "frmEMSS143_2.frx":05EC
      FormatStyle(4)  =   "frmEMSS143_2.frx":06A0
      FormatStyle(5)  =   "frmEMSS143_2.frx":0778
      FormatStyle(6)  =   "frmEMSS143_2.frx":0830
      ImageCount      =   0
      PrinterProperties=   "frmEMSS143_2.frx":0910
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   5160
      Width           =   1095
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงือนไขการค้นหา"
      Height          =   1020
      Left            =   120
      TabIndex        =   9
      Top             =   0
      Width           =   8175
      Begin VB.ComboBox cboOfficerType 
         Height          =   315
         ItemData        =   "frmEMSS143_2.frx":0AE8
         Left            =   4680
         List            =   "frmEMSS143_2.frx":0AEA
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   600
         Width           =   2175
      End
      Begin EMS.SmartTextBox txtFirstName 
         Height          =   315
         Left            =   1155
         TabIndex        =   0
         Top             =   240
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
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
      Begin VB.CommandButton txtSearch 
         Caption         =   "ค้นหา"
         Height          =   315
         Left            =   6960
         TabIndex        =   4
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   315
         Left            =   6960
         TabIndex        =   5
         Top             =   600
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtLastName 
         Height          =   315
         Left            =   4680
         TabIndex        =   1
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
      Begin EMS.SmartTextBox txtPosition 
         Height          =   315
         Left            =   1155
         TabIndex        =   2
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
      Begin VB.Label lblOfficerType 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทเจ้าหน้าที่"
         Height          =   255
         Left            =   3435
         TabIndex        =   13
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label lblPosition 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อตำแหน่ง"
         Height          =   195
         Left            =   255
         TabIndex        =   12
         Top             =   600
         Width           =   795
      End
      Begin VB.Label lblFirstName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อ"
         Height          =   195
         Left            =   855
         TabIndex        =   11
         Top             =   240
         Width           =   195
      End
      Begin VB.Label lblLastName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "นามสกุล"
         Height          =   195
         Left            =   4065
         TabIndex        =   10
         Top             =   240
         Width           =   585
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7200
      TabIndex        =   8
      Top             =   5160
      Width           =   1095
   End
End
Attribute VB_Name = "frmEMSS143_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS143_2"
Private Const SCREEN_ID = "EMSS143_2"
Private Const TITLE_NAME = "ข้อมูลทะเบียนรายชื่อเจ้าหน้าที่"

Private Const CONST_COL_COUNT = 14

Private mLock As ClsLockUI
Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private Card_ID As String
Private Org_ID As String
Private TName As String
Private FName As String
Private LName As String
Private Officer_Type As String
Private Pos_Code As String
Private Pos_Name As String
Private detail As String
Private Status_Active As String
Private Create_User As String
Private Create_Date As String
Private Update_User As String
Private Update_Date As String

Private m_ORG_ID As String
Private m_Status As String

Private Enum COL
   Col_Card_ID = 0
   Col_First_Name
   Col_Last_Name
   Col_Pos_Code
   Col_Pos_Name
   Col_Officer_Type
   Col_Status
   'Hide Grid
   Col_Org_ID
   Col_Title_Name
   Col_Remark
   Col_Create_User
   Col_Create_Date
   Col_Update_User
   Col_Update_Date
End Enum

Public Property Let P_ORG_ID(pValue As String)
   m_ORG_ID = pValue
End Property

Public Property Let P_STATUS(pValue As String)
   m_Status = pValue
End Property

Public Property Get cardId() As String
   cardId = Card_ID
End Property

Public Property Get orgId() As String
   orgId = Org_ID
End Property

Public Property Get titleName() As String
   titleName = TName
End Property

Public Property Get firstName() As String
   firstName = FName
End Property

Public Property Get lastName() As String
   lastName = LName
End Property

Public Property Get OfficerType() As String
     OfficerType = Officer_Type
End Property

Public Property Get PositionCode() As String
   PositionCode = Pos_Code
End Property

Public Property Get PositionName() As String
   PositionName = Pos_Name
End Property

Public Property Get Remark() As String
   Remark = detail
End Property

Public Property Get Status() As String
   Status = Status_Active
End Property

Public Property Get CreateUser() As String
   CreateUser = Create_User
End Property

Public Property Get CreateDate() As String
   CreateDate = Create_Date
End Property

Public Property Get UpdateUser() As String
   UpdateUser = Update_User
End Property

Public Property Get UpdateDate() As String
   UpdateDate = Update_Date
End Property

'==================================== SUB PROGRAM ==============================

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   
   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   
   If (Trim$(txtFirstName.Text) = "") And (Trim$(txtLastName.Text) = "") And (Trim$(txtPosition.Text) = "") And (cboOfficerType.listindex < 1) Then
      Call GetResMsg(0, GetMsg(Missing_Data, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtFirstName.Visible And txtFirstName.Enabled Then
         txtFirstName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function InitGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขบัตรประจำตัวประชาชน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "นามสกุล", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสตำแหน่ง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อตำแหน่ง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเจ้าหน้าที่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)

   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 460)
   Call mCArray.Init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub LoadComboData()
On Error GoTo ErrHandle

   cboOfficerType.AddItem ""
   cboOfficerType.AddItem ("ข้าราชการ")
   cboOfficerType.AddItem ("พนักงานราชการ")
   cboOfficerType.AddItem ("ลูกจ้างประจำ")
   cboOfficerType.AddItem ("ลูกจ้างชั่วคราว")
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim First_Name As String
   Dim Last_Name As String
   Dim Position As String
   Dim Officer_Type As String
   Dim sData As String
   Dim rowcount As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long
   
   Dim Org_ID As String
   Dim firstName As String
   Dim FirstNameFlag As String
   Dim lastName As String
   Dim LastNameFlag As String
   Dim posName As String
   Dim PosNameFlag As String
   Dim OfficerType As String
   
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_CardID As String
   Dim out_OrgID As String
   Dim out_TitleName As String
   Dim out_FirstName As String
   Dim out_LastName As String
   Dim out_OfficerType As String
   Dim out_PositionCode As String
   Dim out_PositionName As String
   Dim out_Remark As String
   Dim out_Status As String
   Dim out_CreateUser As String
   Dim out_CreateDate As String
   Dim out_UpdateUser As String
   Dim out_UpdateDate As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_CardID As Long
   Dim lng_OrgID As Long
   Dim lng_TitleName As Long
   Dim lng_FirstName As Long
   Dim lng_LastName As Long
   Dim lng_OfficerType As Long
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
   mCGridEX.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If m_ORG_ID = "" Then
      Org_ID = gUser.Org_ID
   Else
      Org_ID = m_ORG_ID
   End If
   
   firstName = ReplaceStarWithPercent(Trim$(txtFirstName.Text), FirstNameFlag)
   lastName = ReplaceStarWithPercent(Trim$(txtLastName.Text), LastNameFlag)
   posName = ReplaceStarWithPercent(Trim$(txtPosition.Text), PosNameFlag)
   
   Select Case cboOfficerType.listindex
      Case 1: OfficerType = modConstants.GOV_OFFICER_CODE
      Case 2: OfficerType = modConstants.CON_OFFICER_CODE
      Case 3: OfficerType = modConstants.EMP_OFFICER_CODE
      Case 4: OfficerType = modConstants.TEMP_OFFICER_CODE
   End Select
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FIRST_NAME", firstName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FIRST_NAME_FLAG", FirstNameFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LAST_NAME", lastName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LAST_NAME_FLAG", LastNameFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POS_NAME", posName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POS_NAME_FLAG", PosNameFlag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFFICER_TYPE", OfficerType) Then GoTo BEFORE_EXIT
   
   If m_Status <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "STATUS", m_Status) Then GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "E1_LstOfficer", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_CardID = SASDGetValue(gSaSc, rcode, "CARD_ID")
   out_OrgID = SASDGetValue(gSaSc, rcode, "ORG_ID")
   out_TitleName = SASDGetValue(gSaSc, rcode, "TITLE_NAME")
   out_FirstName = SASDGetValue(gSaSc, rcode, "FIRST_NAME")
   out_LastName = SASDGetValue(gSaSc, rcode, "LAST_NAME")
   out_OfficerType = SASDGetValue(gSaSc, rcode, "OFFICER_TYPE")
   out_PositionCode = SASDGetValue(gSaSc, rcode, "POS_CODE")
   out_PositionName = SASDGetValue(gSaSc, rcode, "POS_NAME")
   out_Remark = SASDGetValue(gSaSc, rcode, "REMARK")
   out_Status = SASDGetValue(gSaSc, rcode, "STATUS")
   out_CreateUser = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   out_CreateDate = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   out_UpdateUser = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   out_UpdateDate = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   lng_CardID = 1
   lng_OrgID = 1
   lng_TitleName = 1
   lng_FirstName = 1
   lng_LastName = 1
   lng_OfficerType = 1
   lng_PositionCode = 1
   lng_PositionName = 1
   lng_Remark = 1
   lng_Status = 1
   lng_CreateUser = 1
   lng_CreateDate = 1
   lng_UpdateUser = 1
   lng_UpdateDate = 1
   
   For i = 0 To rowcount - 1
      pData(COL.Col_Card_ID) = FormatCardId(Trim$(GetParam(out_CardID, lng_CardID, blnEOF)))
      pData(COL.Col_Org_ID) = Trim$(GetParam(out_OrgID, lng_OrgID, blnEOF))
      pData(COL.Col_Title_Name) = Trim$(GetParam(out_TitleName, lng_TitleName, blnEOF))
      pData(COL.Col_First_Name) = Trim$(GetParam(out_FirstName, lng_FirstName, blnEOF))
      pData(COL.Col_Last_Name) = Trim$(GetParam(out_LastName, lng_LastName, blnEOF))
      
      pData(COL.Col_Officer_Type) = Trim$(GetParam(out_OfficerType, lng_OfficerType, blnEOF))
      Select Case pData(COL.Col_Officer_Type)
         Case "G": pData(COL.Col_Officer_Type) = modConstants.GOV_OFFICER_NAME
         Case "C": pData(COL.Col_Officer_Type) = modConstants.CON_OFFICER_NAME
         Case "E": pData(COL.Col_Officer_Type) = modConstants.EMP_OFFICER_NAME
         Case "T": pData(COL.Col_Officer_Type) = modConstants.TEMP_OFFICER_NAME
      End Select
      
      pData(COL.Col_Pos_Code) = Trim$(GetParam(out_PositionCode, lng_PositionCode, blnEOF))
      pData(COL.Col_Pos_Name) = Trim$(GetParam(out_PositionName, lng_PositionName, blnEOF))
      pData(COL.Col_Remark) = Trim$(GetParam(out_Remark, lng_Remark, blnEOF))
      
      pData(COL.Col_Status) = Trim$(GetParam(out_Status, lng_Status, blnEOF))
      If pData(COL.Col_Status) = ACTIVE_CODE Then
         pData(COL.Col_Status) = ACTIVE_NAME
      Else
         pData(COL.Col_Status) = CANCEL_NAME
      End If
   
      pData(COL.Col_Create_User) = Trim$(GetParam(out_CreateUser, lng_CreateUser, blnEOF))
      pData(COL.Col_Create_Date) = modDate.ThaiDate(Trim$(GetParam(out_CreateDate, lng_CreateDate, blnEOF)))
      pData(COL.Col_Update_User) = Trim$(GetParam(out_UpdateUser, lng_UpdateUser, blnEOF))
      pData(COL.Col_Update_Date) = modDate.ThaiDate(Trim$(GetParam(out_UpdateDate, lng_UpdateDate, blnEOF)))
      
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
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub cboOfficerType_Click()
On Error GoTo ErrHandle
   
   If grdData.rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfficerType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'================================== EVENT ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New ClsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid

   Call LoadComboData
   Call LoadData
   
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
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmEMSS143_2 = Nothing
   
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
         Card_ID = mCArray(grdData.row, COL.Col_Card_ID)
         Org_ID = mCArray(grdData.row, COL.Col_Org_ID)
         TName = mCArray(grdData.row, COL.Col_Title_Name)
         FName = mCArray(grdData.row, COL.Col_First_Name)
         LName = mCArray(grdData.row, COL.Col_Last_Name)
         Officer_Type = mCArray(grdData.row, COL.Col_Officer_Type)
         Pos_Code = mCArray(grdData.row, COL.Col_Pos_Code)
         Pos_Name = mCArray(grdData.row, COL.Col_Pos_Name)
         detail = mCArray(grdData.row, COL.Col_Remark)
         Status_Active = mCArray(grdData.row, COL.Col_Status)
         Create_User = mCArray(grdData.row, COL.Col_Create_User)
         Create_Date = mCArray(grdData.row, COL.Col_Create_Date)
         Update_User = mCArray(grdData.row, COL.Col_Update_User)
         Update_Date = mCArray(grdData.row, COL.Col_Update_Date)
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

'======================================= BUTTON ================================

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
       
      If TypeOf obj Is ComboBox Then
         obj.listindex = 0
      End If
   Next obj
   
   mCArray.Clear
   mCGridEX.Rebind
   
   mLock.UnlockUI
   cmdSelect.Enabled = False
   If txtFirstName.Visible And txtFirstName.Enabled Then
      txtFirstName.SetFocus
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

Private Sub txtFirstName_Change()
On Error GoTo ErrHandle

   If grdData.rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFirstName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtLastName_Change()
On Error GoTo ErrHandle
   
   If grdData.rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLastName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosition_Change()
On Error GoTo ErrHandle
   
   If grdData.rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosition_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then
      cmdSelect.Enabled = False
      mLock.UnlockUI
      If txtFirstName.Visible And txtFirstName.Enabled Then
         txtFirstName.SetFocus
      End If
   Else
      cmdSelect.Enabled = True
      mLock.UnlockUI
      If grdData.Visible And grdData.Enabled Then
         grdData.SetFocus
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
         Card_ID = mCArray(grdData.row, COL.Col_Card_ID)
         Org_ID = mCArray(grdData.row, COL.Col_Org_ID)
         TName = mCArray(grdData.row, COL.Col_Title_Name)
         FName = mCArray(grdData.row, COL.Col_First_Name)
         LName = mCArray(grdData.row, COL.Col_Last_Name)
         Officer_Type = mCArray(grdData.row, COL.Col_Officer_Type)
         Pos_Code = mCArray(grdData.row, COL.Col_Pos_Code)
         Pos_Name = mCArray(grdData.row, COL.Col_Pos_Name)
         detail = mCArray(grdData.row, COL.Col_Remark)
         Status_Active = mCArray(grdData.row, COL.Col_Status)
         Create_User = mCArray(grdData.row, COL.Col_Create_User)
         Create_Date = mCArray(grdData.row, COL.Col_Create_Date)
         Update_User = mCArray(grdData.row, COL.Col_Update_User)
         Update_Date = mCArray(grdData.row, COL.Col_Update_Date)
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
