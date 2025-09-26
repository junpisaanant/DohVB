VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCL004 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาทะเบียนวัสดุสำนักงาน"
   ClientHeight    =   5865
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8400
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5865
   ScaleWidth      =   8400
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1545
      Left            =   70
      TabIndex        =   5
      Top             =   60
      Width           =   8235
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   1785
         Style           =   2  'Dropdown List
         TabIndex        =   13
         Top             =   1020
         Width           =   1695
      End
      Begin VB.CommandButton cmdClearCon 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6780
         TabIndex        =   1
         Top             =   660
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6780
         TabIndex        =   0
         Top             =   300
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtMatTypeCode 
         Height          =   315
         Left            =   1785
         TabIndex        =   6
         Top             =   300
         Width           =   1260
         _ExtentX        =   2223
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   9999999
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
      Begin EMS.SmartTextBox txtMatName 
         Height          =   315
         Left            =   4920
         TabIndex        =   7
         Top             =   660
         Width           =   1740
         _ExtentX        =   3069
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
      Begin EMS.SmartTextBox txtMatCode 
         Height          =   315
         Left            =   1785
         TabIndex        =   11
         Top             =   660
         Width           =   1695
         _ExtentX        =   2990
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
      Begin EMS.SmartTextBox txtMatTypeName 
         Height          =   315
         Left            =   4920
         TabIndex        =   15
         Top             =   300
         Width           =   1740
         _ExtentX        =   3069
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   9999999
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
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อประเภทวัสดุสำนักงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   5
         Left            =   3165
         TabIndex        =   16
         Top             =   360
         Width           =   1695
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   8
         Left            =   1245
         TabIndex        =   14
         Top             =   1080
         Width           =   465
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขวัสดุสำนักงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   12
         Top             =   720
         Width           =   1590
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทวัสดุสำนักงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   210
         TabIndex        =   10
         Top             =   360
         Width           =   1500
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อวัสดุสำนักงาน"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   3720
         TabIndex        =   9
         Top             =   720
         Width           =   1140
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ขนาด/ลักษณะ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Index           =   4
         Left            =   960
         TabIndex        =   8
         Top             =   2325
         Width           =   990
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   3
      Top             =   5415
      Width           =   1230
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7065
      TabIndex        =   4
      Top             =   5415
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3660
      Left            =   60
      TabIndex        =   2
      Top             =   1665
      Width           =   8250
      _ExtentX        =   14552
      _ExtentY        =   6456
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
      FormatStyle(1)  =   "frmACCL004.frx":0000
      FormatStyle(2)  =   "frmACCL004.frx":015C
      FormatStyle(3)  =   "frmACCL004.frx":020C
      FormatStyle(4)  =   "frmACCL004.frx":02C0
      FormatStyle(5)  =   "frmACCL004.frx":0398
      FormatStyle(6)  =   "frmACCL004.frx":0450
      FormatStyle(7)  =   "frmACCL004.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCL004.frx":0550
   End
End
Attribute VB_Name = "frmACCL004"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCL004"
Private Const TITLE_NAME As String = "ค้นหาทะเบียนวัสดุสำนักงาน"
Private Const TITLE_NAME2 As String = "เลือกข้อมูลทะเบียนวัสดุสำนักงาน"
Private Const SCREEN_ID As String = "ACCL004"

Private mSelected As Boolean

Private mOfficeMatId As String
Private mOfficeMatName As String
Private mOfficeMatCode As String
Private mClsOM As clsOfficeMat
Private mColClsOM As Collection
Private mStatus As String
Private mShowDataFromColClsOM As Boolean

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private MainMode As Enum_ScrMode

Public Property Let ColOfClsOM(pData As Collection)
   Set mColClsOM = pData
End Property

Public Property Let ShowDataFromColClsOM(pData As Boolean)
   mShowDataFromColClsOM = pData
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_OFFICE_MAT_NAME() As String
   P_OFFICE_MAT_NAME = mOfficeMatName
End Property

Public Property Get P_OFFICE_MAT_CODE() As String
   P_OFFICE_MAT_CODE = mOfficeMatCode
End Property

Public Property Get P_OFFICE_MAT_ID() As String
   P_OFFICE_MAT_ID = mOfficeMatId
End Property

Public Property Get P_CLS_OFFICE_MAT() As clsOfficeMat
   Set P_CLS_OFFICE_MAT = mClsOM
End Property

Public Property Let P_STATUS(value As String)
   mStatus = value
End Property

Private Sub SetCboStatusByProperty()
On Error GoTo ErrHandle

   If mStatus = "Y" Then
      cboStatus.listindex = 0
   ElseIf mStatus = "N" Then
      cboStatus.listindex = 1
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCboStatusByProperty")
   Err.Raise gErrhandler.LastErrNo, "SetCboStatusByProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 1, jgexAlignCenter, , , False)
  
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทวัสดุสำนักงาน", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขวัสดุสำนักงาน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อวัสดุสำนักงาน", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขนาด/ลักษณะ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนอย่างสูง", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนอย่างต่ำ", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_TYPE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_TYPE_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_CODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_NAME", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_MAKE_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICE_MAT_MAKE_CODE", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 17

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(Enum_OffMatData.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetSmartTextBoxProperty(txtMatTypeCode, i, , , 2, Align_Center)
   Call SetSmartTextBoxProperty(txtMatTypeName, i, , , gMaxLengthName50)
   
   Call SetSmartTextBoxProperty(txtMatCode, i, , , 20)
   Call SetSmartTextBoxProperty(txtMatName, i, , , gMaxLengthName50)
   
   Call SetCtrlProperty(cboStatus, i)
   
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdClearCon, i)
   
   Call SetCtrlProperty(grdData, i)
   
   Call SetCtrlProperty(cmdChoose, i)
   Call SetCtrlProperty(cmdClose, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdData.Enabled = False
         cmdChoose.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdChoose.Enabled = True
         
         mLock.UnlockUI
         If grdData.Visible And grdData.Enabled Then
            grdData.SetFocus
         End If
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub AddComboData()
On Error GoTo ErrHandle

   cboStatus.Clear
   
   cboStatus.AddItem "ใช้งาน"
   cboStatus.AddItem "ยกเลิก"
   cboStatus.AddItem "ทั้งหมด"
   
   cboStatus.listindex = cboStatus.ListCount - 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddComboData")
   Err.Raise gErrhandler.LastErrNo, "AddComboData", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim RowCount As Integer

Dim i As Integer

Dim pData() As String
Dim sServiceName As String
Dim cls As clsPipeData

LoadData = False

   mCArray.Clear
   mCGridEx.Rebind

   sServiceName = "E10_LstOfficeMat"
   mStatus = GetCondition(cboStatus.listindex, 0, 1, "Y", "N")
      
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_CODE", txtMatTypeCode.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_NAME", txtMatTypeName.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_CODE", txtMatCode.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_NAME", txtMatName.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "STATUS", mStatus) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, lngSout) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, lngSout, ROW_COUNT))
   
   Set cls = New clsPipeData
   ReDim pData(Enum_OffMatData.C_COUNT) As String
   
   With cls
   
      Call .init(gSaSc, ColumnPipe, RowCount, Enum_OffMatData.C_COUNT, lngSout)
      
      Call .SetValue(Enum_OffMatData.C_OFFICE_MAT_ID, "OFFICE_MAT_ID")
      Call .SetValue(Enum_OffMatData.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      Call .SetValue(Enum_OffMatData.C_OFFICE_MAT_CODE, "OFFICE_MAT_CODE")
      Call .SetValue(Enum_OffMatData.C_OFFICE_MAT_NAME, "OFFICE_MAT_NAME")
      Call .SetValue(Enum_OffMatData.C_UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
      Call .SetValue(Enum_OffMatData.C_OFFICE_MAT_MAKE_NAME, "OFFICE_MAT_MAKE_NAME")
      Call .SetValue(Enum_OffMatData.C_OFFICE_MAT_SIZE, "OFFICE_MAT_SIZE")
      Call .SetValue(Enum_OffMatData.C_UPPER_LIMIT, "UPPER_LIMIT")
      Call .SetValue(Enum_OffMatData.C_LOWER_LIMIT, "LOWER_LIMIT")
      Call .SetValue(Enum_OffMatData.C_REMARK, "REMARK")
      Call .SetValue(Enum_OffMatData.C_STATUS, "STATUS")
      
      Call .SetValue(Enum_OffMatData.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
      Call .SetValue(Enum_OffMatData.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
      Call .SetValue(Enum_OffMatData.C_UNIT_ID, "UNIT_ID")
      Call .SetValue(Enum_OffMatData.C_UNIT_CODE, "UNIT_CODE")
      Call .SetValue(Enum_OffMatData.C_UNIT_NAME, "UNIT_NAME")
      Call .SetValue(Enum_OffMatData.C_OFFICE_MAT_MAKE_ID, "OFFICE_MAT_MAKE_ID")
      Call .SetValue(Enum_OffMatData.C_OFFICE_MAT_MAKE_CODE, "OFFICE_MAT_MAKE_CODE")
      
      For i = 0 To RowCount - 1
      
         pData(Enum_OffMatData.C_OFFICE_MAT_ID) = .GetValue(Enum_OffMatData.C_OFFICE_MAT_ID)
         pData(Enum_OffMatData.C_OFFICE_MAT_TYPE_NAME) = .GetValue(Enum_OffMatData.C_OFFICE_MAT_TYPE_NAME)
         pData(Enum_OffMatData.C_OFFICE_MAT_CODE) = .GetValue(Enum_OffMatData.C_OFFICE_MAT_CODE)
         pData(Enum_OffMatData.C_OFFICE_MAT_NAME) = .GetValue(Enum_OffMatData.C_OFFICE_MAT_NAME)
         pData(Enum_OffMatData.C_UNIT_SHORT_NAME) = .GetValue(Enum_OffMatData.C_UNIT_SHORT_NAME)
         pData(Enum_OffMatData.C_OFFICE_MAT_MAKE_NAME) = .GetValue(Enum_OffMatData.C_OFFICE_MAT_MAKE_NAME)
         pData(Enum_OffMatData.C_OFFICE_MAT_SIZE) = .GetValue(Enum_OffMatData.C_OFFICE_MAT_SIZE)
         pData(Enum_OffMatData.C_UPPER_LIMIT) = .GetValue(Enum_OffMatData.C_UPPER_LIMIT)
         pData(Enum_OffMatData.C_LOWER_LIMIT) = .GetValue(Enum_OffMatData.C_LOWER_LIMIT)
         pData(Enum_OffMatData.C_REMARK) = .GetValue(Enum_OffMatData.C_REMARK)
         pData(Enum_OffMatData.C_STATUS) = GetCondition(.GetValue(Enum_OffMatData.C_STATUS), "Y", "N", "ใช้งาน", "ยกเลิก")
         
         pData(Enum_OffMatData.C_OFFICE_MAT_TYPE_ID) = .GetValue(Enum_OffMatData.C_OFFICE_MAT_TYPE_ID)
         pData(Enum_OffMatData.C_OFFICE_MAT_TYPE_CODE) = .GetValue(Enum_OffMatData.C_OFFICE_MAT_TYPE_CODE)
         pData(Enum_OffMatData.C_UNIT_ID) = .GetValue(Enum_OffMatData.C_UNIT_ID)
         pData(Enum_OffMatData.C_UNIT_CODE) = .GetValue(Enum_OffMatData.C_UNIT_CODE)
         pData(Enum_OffMatData.C_UNIT_NAME) = .GetValue(Enum_OffMatData.C_UNIT_NAME)
         pData(Enum_OffMatData.C_OFFICE_MAT_MAKE_ID) = .GetValue(Enum_OffMatData.C_OFFICE_MAT_MAKE_ID)
         pData(Enum_OffMatData.C_OFFICE_MAT_MAKE_CODE) = .GetValue(Enum_OffMatData.C_OFFICE_MAT_MAKE_CODE)

         mCArray.Add pData
      Next i
   
   End With
   
   mCGridEx.Rebind
   
   Set cls = Nothing

LoadData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

ValidateData = False

   If txtMatTypeCode.Text = "" _
      And txtMatTypeName.Text = "" _
      And txtMatCode.Text = "" _
      And txtMatName.Text = "" Then
      
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMatTypeCode.Visible = True And txtMatTypeCode.Enabled = True Then
         txtMatTypeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtMatTypeCode.Text) <> "" Then
      If Len(txtMatTypeCode.Text) <> 2 Then
         Call GetResMsg(0, GetMsg(Invalid_Lenght, lblData(0).Caption, "2"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtMatTypeCode.Visible = True And txtMatTypeCode.Enabled = True Then
            txtMatTypeCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle

   txtMatTypeCode.Text = ""
   txtMatTypeName.Text = ""
   
   txtMatCode.Text = ""
   txtMatName.Text = ""
   
   If cboStatus.Enabled Then
      cboStatus.listindex = cboStatus.ListCount - 1
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   
   mCArray.Clear
   mCGridEx.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle

   If grdData.row = 0 Then GoTo BEFORE_EXIT

   mOfficeMatId = mCArray(grdData.row, Enum_OffMatData.C_OFFICE_MAT_ID)
   mOfficeMatCode = mCArray(grdData.row, Enum_OffMatData.C_OFFICE_MAT_CODE)
   mOfficeMatName = mCArray(grdData.row, Enum_OffMatData.C_OFFICE_MAT_NAME)
   
   If Not mShowDataFromColClsOM Then
      Set mClsOM = New clsOfficeMat
      
      mClsOM.P_OFFICE_MAT_ID = mCArray(grdData.row, Enum_OffMatData.C_OFFICE_MAT_ID)
      mClsOM.P_OFFICE_MAT_CODE = mCArray(grdData.row, Enum_OffMatData.C_OFFICE_MAT_CODE)
      mClsOM.P_OFFICE_MAT_NAME = mCArray(grdData.row, Enum_OffMatData.C_OFFICE_MAT_NAME)
      mClsOM.P_OFFICE_MAT_TYPE_ID = mCArray(grdData.row, Enum_OffMatData.C_OFFICE_MAT_TYPE_ID)
      mClsOM.P_OFFICE_MAT_TYPE_CODE = mCArray(grdData.row, Enum_OffMatData.C_OFFICE_MAT_TYPE_CODE)
      mClsOM.P_OFFICE_MAT_TYPE_NAME = mCArray(grdData.row, Enum_OffMatData.C_OFFICE_MAT_TYPE_NAME)
      mClsOM.P_UNIT_ID = mCArray(grdData.row, Enum_OffMatData.C_UNIT_ID)
      mClsOM.P_UNIT_CODE = mCArray(grdData.row, Enum_OffMatData.C_UNIT_CODE)
      mClsOM.P_UNIT_SHORT_NAME = mCArray(grdData.row, Enum_OffMatData.C_UNIT_SHORT_NAME)
      mClsOM.P_UNIT_NAME = mCArray(grdData.row, Enum_OffMatData.C_UNIT_NAME)
      mClsOM.P_OFFICE_MAT_MAKE_ID = mCArray(grdData.row, Enum_OffMatData.C_OFFICE_MAT_MAKE_ID)
      mClsOM.P_OFFICE_MAT_MAKE_CODE = mCArray(grdData.row, Enum_OffMatData.C_OFFICE_MAT_MAKE_CODE)
      mClsOM.P_OFFICE_MAT_MAKE_NAME = mCArray(grdData.row, Enum_OffMatData.C_OFFICE_MAT_MAKE_NAME)
      mClsOM.P_OFFICE_MAT_SIZE = mCArray(grdData.row, Enum_OffMatData.C_OFFICE_MAT_SIZE)
      mClsOM.P_LOWER_LIMIT = mCArray(grdData.row, Enum_OffMatData.C_LOWER_LIMIT)
      mClsOM.P_UPPER_LIMIT = mCArray(grdData.row, Enum_OffMatData.C_UPPER_LIMIT)
      mClsOM.P_REMARK = mCArray(grdData.row, Enum_OffMatData.C_REMARK)
      mClsOM.P_STATUS = mCArray(grdData.row, Enum_OffMatData.C_STATUS)
   Else
      If Not mColClsOM Is Nothing Then
         If mColClsOM.count > 0 Then
            Set mClsOM = mColClsOM.Item(grdData.row)
         Else
            Set mClsOM = New clsOfficeMat
         End If
      Else
         Set mClsOM = New clsOfficeMat
      End If
   End If
   
   mSelected = True
   
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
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

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle

   Call SelectData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClearCon_Click()
On Error GoTo ErrHandle

   Call ClearField
   
   If txtMatTypeCode.Visible And txtMatTypeCode.Enabled Then
      txtMatTypeCode.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClearCon_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   MainMode = Initial
   Call SetLocalMode(MainMode)
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT
   
   MainMode = Ready
   Call SetLocalMode(MainMode)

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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCArray = New CgrdArray
   Set mCGridEx = New CGridEX
   Set mClsOM = New clsOfficeMat
   
   Me.tag = SCREEN_ID
   If Not mShowDataFromColClsOM Then
      Me.Caption = SetFormCaption(TITLE_NAME, SCREEN_ID)
   Else
      Me.Caption = SetFormCaption(TITLE_NAME2, SCREEN_ID)
   End If
   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call InitCtrlProperty
   Call AddComboData
   
   Call CenterForm(Me)
   
   If mStatus <> "" Then
      Call SetCboStatusByProperty
      cboStatus.Enabled = False
   End If
   
   If mShowDataFromColClsOM Then
      Call SetFrmForShowDataOnly
      If ShowDataInColClsOM Then
         MainMode = Ready
      Else
         MainMode = Initial
      End If
   Else
      MainMode = Initial
   End If

   Call SetLocalMode(MainMode)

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
   Set frmACCL004 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   Call SelectData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStatus_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   MainMode = Initial
   Call SetLocalMode(MainMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMatCode_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   MainMode = Initial
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMatCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMatName_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   MainMode = Initial
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMatName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMatTypeCode_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   MainMode = Initial
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMatTypeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMatTypeName_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   MainMode = Initial
   Call SetLocalMode(MainMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMatTypeName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetFrmForShowDataOnly()
On Error GoTo ErrHandle

   grdData.Height = grdData.Height + (grdData.Top - fraCondition.Top)
   grdData.Top = fraCondition.Top
   fraCondition.Visible = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFrmForShowDataOnly")
   Err.Raise gErrhandler.LastErrNo, "SetFrmForShowDataOnly", gErrhandler.LastErrMsg
End Sub

Private Function ShowDataInColClsOM() As Boolean
On Error GoTo ErrHandle
   Dim clsOM As clsOfficeMat
   Dim pData() As String
   Dim i As Integer
   
   ShowDataInColClsOM = False
   
   mCArray.Clear
   mCGridEx.Rebind

   If mColClsOM Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   
   If mColClsOM.count <= 0 Then
      GoTo BEFORE_EXIT
   End If
      
   ReDim pData(Enum_OffMatData.C_COUNT) As String

   For i = 1 To mColClsOM.count
      Set clsOM = mColClsOM.Item(i)
      With clsOM
         pData(Enum_OffMatData.C_OFFICE_MAT_ID) = .P_OFFICE_MAT_ID
         pData(Enum_OffMatData.C_OFFICE_MAT_TYPE_NAME) = .P_OFFICE_MAT_TYPE_NAME
         pData(Enum_OffMatData.C_OFFICE_MAT_CODE) = .P_OFFICE_MAT_CODE
         pData(Enum_OffMatData.C_OFFICE_MAT_NAME) = .P_OFFICE_MAT_NAME
         pData(Enum_OffMatData.C_UNIT_SHORT_NAME) = .P_UNIT_SHORT_NAME
         pData(Enum_OffMatData.C_OFFICE_MAT_MAKE_NAME) = .P_OFFICE_MAT_MAKE_NAME
         pData(Enum_OffMatData.C_OFFICE_MAT_SIZE) = .P_OFFICE_MAT_SIZE
         pData(Enum_OffMatData.C_UPPER_LIMIT) = .P_UPPER_LIMIT
         pData(Enum_OffMatData.C_LOWER_LIMIT) = .P_LOWER_LIMIT
         pData(Enum_OffMatData.C_REMARK) = .P_REMARK
         pData(Enum_OffMatData.C_STATUS) = .P_STATUS_DESC
         
         pData(Enum_OffMatData.C_OFFICE_MAT_TYPE_ID) = .P_OFFICE_MAT_TYPE_ID
         pData(Enum_OffMatData.C_OFFICE_MAT_TYPE_CODE) = .P_OFFICE_MAT_TYPE_CODE
         pData(Enum_OffMatData.C_UNIT_ID) = .P_UNIT_ID
         pData(Enum_OffMatData.C_UNIT_CODE) = .P_UNIT_CODE
         pData(Enum_OffMatData.C_UNIT_NAME) = .P_UNIT_NAME
         pData(Enum_OffMatData.C_OFFICE_MAT_MAKE_ID) = .P_OFFICE_MAT_MAKE_ID
         pData(Enum_OffMatData.C_OFFICE_MAT_MAKE_CODE) = .P_OFFICE_MAT_MAKE_NAME
      End With

      mCArray.Add pData
      
   Next i
      
   mCGridEx.Rebind
   
   ShowDataInColClsOM = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowDataInColClsOM")
   Err.Raise gErrhandler.LastErrNo, "ShowDataInColClsOM", gErrhandler.LastErrMsg
End Function
