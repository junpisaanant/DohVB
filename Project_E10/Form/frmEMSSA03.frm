VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA03 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7860
   ClientLeft      =   90
   ClientTop       =   1860
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   7860
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   4
      Top             =   6645
      Width           =   1185
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1230
      TabIndex        =   5
      Top             =   6645
      Width           =   1185
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2460
      TabIndex        =   6
      Top             =   6645
      Width           =   1185
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9225
      TabIndex        =   9
      Top             =   6645
      Width           =   1185
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3675
      TabIndex        =   7
      Top             =   6645
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   0
      TabIndex        =   12
      Top             =   10
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Enabled         =   0   'False
         Height          =   435
         Left            =   60
         TabIndex        =   16
         Top             =   6000
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9615
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   105
            Width           =   1800
            _ExtentX        =   3175
            _ExtentY        =   556
            BackColor       =   14936298
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6315
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   90
            Width           =   2205
            _ExtentX        =   3889
            _ExtentY        =   556
            BackColor       =   14936298
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
            Left            =   3675
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   105
            Width           =   1800
            _ExtentX        =   3175
            _ExtentY        =   556
            BackColor       =   14936298
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   615
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   105
            Width           =   2205
            _ExtentX        =   3889
            _ExtentY        =   556
            BackColor       =   14936298
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            Id              =   ""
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
         Begin VB.Label lblData 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Index           =   3
            Left            =   90
            TabIndex        =   24
            Top             =   165
            Width           =   435
         End
         Begin VB.Label lblData 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Index           =   4
            Left            =   2970
            TabIndex        =   23
            Top             =   165
            Width           =   645
         End
         Begin VB.Label lblData 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Index           =   6
            Left            =   8670
            TabIndex        =   22
            Top             =   165
            Width           =   885
         End
         Begin VB.Label lblData 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Index           =   5
            Left            =   5565
            TabIndex        =   21
            Top             =   165
            Width           =   675
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4785
         Left            =   180
         TabIndex        =   0
         Top             =   240
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   8440
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         ItemCount       =   0
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSSA03.frx":0000
         FormatStyle(2)  =   "frmEMSSA03.frx":015C
         FormatStyle(3)  =   "frmEMSSA03.frx":020C
         FormatStyle(4)  =   "frmEMSSA03.frx":02C0
         FormatStyle(5)  =   "frmEMSSA03.frx":0398
         FormatStyle(6)  =   "frmEMSSA03.frx":0450
         FormatStyle(7)  =   "frmEMSSA03.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSSA03.frx":0550
      End
      Begin EMS.SmartTextBox txtOfficeMatTypeName 
         Height          =   315
         Left            =   5280
         TabIndex        =   2
         Top             =   5160
         Width           =   5115
         _ExtentX        =   9022
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxValue        =   0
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
      Begin EMS.SmartTextBox txtOfficeMatTypeCode 
         Height          =   315
         Left            =   2700
         TabIndex        =   1
         Top             =   5160
         Width           =   645
         _ExtentX        =   1138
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   2700
         TabIndex        =   3
         Top             =   5580
         Width           =   7695
         _ExtentX        =   13573
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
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
      Begin VB.Label lblTypeName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อประเภทวัสดุสำนักงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3480
         TabIndex        =   15
         Top             =   5220
         Width           =   1695
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1980
         TabIndex        =   14
         Top             =   5640
         Width           =   675
      End
      Begin VB.Label lblTypeCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสประเภทวัสดุสำนักงาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   870
         TabIndex        =   13
         Top             =   5220
         Width           =   1785
      End
      Begin VB.Shape Shape1 
         BorderColor     =   &H00FFFFFF&
         FillColor       =   &H00FFFFFF&
         FillStyle       =   0  'Solid
         Height          =   1215
         Left            =   180
         Shape           =   4  'Rounded Rectangle
         Top             =   4920
         Width           =   11235
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10470
      TabIndex        =   10
      Top             =   6645
      Width           =   1185
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10470
      TabIndex        =   11
      Top             =   6645
      Width           =   1185
   End
   Begin EMS.uEMSPrintSearch ctlPrintSearch 
      Height          =   495
      Left            =   4860
      TabIndex        =   8
      Top             =   6585
      Width           =   5475
      _ExtentX        =   14102
      _ExtentY        =   873
   End
End
Attribute VB_Name = "frmEMSSA03"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSSA03"
Private Const TITLE_NAME As String = "ข้อมูลประเภทวัสดุสำนักงาน"
Private Const SCREEN_ID As String = "EMSSA03"

Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Private Enum GCOL
   C_OFFICE_MAT_TYPE_ID = 0
   C_OFFICE_MAT_TYPE_CODE
   C_OFFICE_MAT_TYPE_NAME
   C_REMARK
   
   C_CREATE_USER
   C_CREATE_DATE
   C_UPDATE_USER
   C_UPDATE_DATE
   
   C_COUNT
End Enum

Private MainMode As Enum_ScrMode

'------------------------ FUCNTION ------------------------

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEx = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทวัสดุสำนักงาน", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทวัสดุสำนักงาน", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 5, jgexAlignLeft)
   
   m_TotalWidth = 11

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional bShowMsg As Boolean) As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim pData() As String
Dim RowCount As Integer
Dim i As Integer
Dim cls As clsPipeData

Dim sServiceName As String

LoadData = False

   mCArray.Clear
   mCGridEx.Rebind

   sServiceName = "E10_LstOfficeMatType"

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "ORDER_OPTION", "3") Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, lngSout, , , bShowMsg) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, lngSout, row_count))
   
   Set cls = New clsPipeData
   ReDim pData(GCOL.C_COUNT) As String
   
   With cls
   
      Call .init(gSaSc, ColumnPipe, RowCount, GCOL.C_COUNT, lngSout)
      
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_ID, "OFFICE_MAT_TYPE_ID")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_CODE, "OFFICE_MAT_TYPE_CODE")
      Call .SetValue(GCOL.C_OFFICE_MAT_TYPE_NAME, "OFFICE_MAT_TYPE_NAME")
      Call .SetValue(GCOL.C_REMARK, "REMARK")
      Call .SetValue(GCOL.C_CREATE_USER, "CREATE_USER")
      Call .SetValue(GCOL.C_CREATE_DATE, "CREATE_DATETIME")
      Call .SetValue(GCOL.C_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(GCOL.C_UPDATE_DATE, "UPDATE_DATETIME")

      For i = 0 To RowCount - 1
      
         pData(GCOL.C_OFFICE_MAT_TYPE_ID) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_ID)
         pData(GCOL.C_OFFICE_MAT_TYPE_CODE) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_CODE)
         pData(GCOL.C_OFFICE_MAT_TYPE_NAME) = .GetValue(GCOL.C_OFFICE_MAT_TYPE_NAME)
         pData(GCOL.C_REMARK) = .GetValue(GCOL.C_REMARK)
         pData(GCOL.C_CREATE_USER) = .GetValue(GCOL.C_CREATE_USER)
         pData(GCOL.C_CREATE_DATE) = ThaiDate(.GetValue(GCOL.C_CREATE_DATE))
         pData(GCOL.C_UPDATE_USER) = .GetValue(GCOL.C_UPDATE_USER)
         pData(GCOL.C_UPDATE_DATE) = ThaiDate(.GetValue(GCOL.C_UPDATE_DATE))

         mCArray.Add pData
      
      Next i
   
   End With
   
   mCGridEx.Rebind

LoadData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim sMatTypeCode As String
Dim sMatTypeName As String
Dim sRemark As String

InsertData = False

   sServiceName = "E10_InsOfficeMatType"

   sMatTypeCode = Trim$(txtOfficeMatTypeCode.Text)
   sMatTypeName = Trim$(txtOfficeMatTypeName.Text)
   sRemark = Trim$(txtRemark.Text)
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_CODE", sMatTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_NAME", sMatTypeName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, lngSout) Then GoTo BEFORE_EXIT

InsertData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertDate")
   Err.Raise gErrhandler.LastErrNo, "InsertDate", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim sMatTypeID As String
Dim sMatTypeCode As String
Dim sMatTypeName As String
Dim sRemark As String

UpdateData = False

   sServiceName = "E10_UpdOfficeMatType"

   sMatTypeID = mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_ID)
   sMatTypeCode = Trim$(txtOfficeMatTypeCode.Text)
   sMatTypeName = Trim$(txtOfficeMatTypeName.Text)
   sRemark = Trim$(txtRemark.Text)
   
   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_ID", sMatTypeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_CODE", sMatTypeCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_NAME", sMatTypeName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, lngSout) Then GoTo BEFORE_EXIT

UpdateData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateData")
   Err.Raise gErrhandler.LastErrNo, "UpdateData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim lngSin As Long
Dim lngSout As Long
Dim sServiceName As String

Dim sMatTypeID As String

DeleteData = False

   sServiceName = "E10_DelOfficeMatType"
   sMatTypeID = mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_ID)

   lngSin = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, lngSin) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, lngSin, "OFFICE_MAT_TYPE_ID", sMatTypeID) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, sServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT, Add_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, lngSout) Then GoTo BEFORE_EXIT

DeleteData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetCtrlProperty(grdData, i)
   Call SetSmartTextBoxProperty(txtOfficeMatTypeCode, i, , , 2)
   Call SetSmartTextBoxProperty(txtOfficeMatTypeName, i, , , gMaxLengthName)
   Call SetSmartTextBoxProperty(txtRemark, i, , , gMaxLengthRemark250)
   
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(ctlPrintSearch, i)
   
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   Call SetCtrlProperty(cmdExit, i)
   
   ctlPrintSearch.SCREEN_NO = SCREEN_ID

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
         
         txtOfficeMatTypeCode.Enabled = False
         txtOfficeMatTypeName.Enabled = False
         txtRemark.Enabled = False
         ctlPrintSearch.Visible = True
         ctlPrintSearch.Enabled = False
      Case Ready
         grdData.Enabled = True
         
         txtOfficeMatTypeCode.Enabled = False
         txtOfficeMatTypeName.Enabled = False
         txtRemark.Enabled = False
         
         mLock.UnlockUI
         If grdData.Visible And grdData.Enabled Then
            grdData.SetFocus
         End If
         
         ctlPrintSearch.Visible = True
         ctlPrintSearch.Enabled = True
         
      Case Add
         grdData.Enabled = False
         
         txtOfficeMatTypeCode.Enabled = True
         txtOfficeMatTypeName.Enabled = True
         txtRemark.Enabled = True
         
         ctlPrintSearch.Visible = False
         ctlPrintSearch.Enabled = False
         
      Case Edit
         grdData.Enabled = False
         
         txtOfficeMatTypeCode.Enabled = True
         txtOfficeMatTypeName.Enabled = True
         txtRemark.Enabled = True
         
         ctlPrintSearch.Visible = False
         ctlPrintSearch.Enabled = False
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData(Optional ValidateType As enum_ValidateType) As Boolean
On Error GoTo ErrHandle

ValidateData = False

   If txtOfficeMatTypeCode.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblTypeCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtOfficeMatTypeCode.Visible = True And txtOfficeMatTypeCode.Enabled = True Then
         txtOfficeMatTypeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtOfficeMatTypeCode.Text, lblTypeCode.Caption, 2, 2, True) Then
      mLock.UnlockUI
      If txtOfficeMatTypeCode.Visible = True And txtOfficeMatTypeCode.Enabled = True Then
         txtOfficeMatTypeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtOfficeMatTypeName.Text, lblTypeName.Caption, 1, 100, True) Then
      mLock.UnlockUI
      If txtOfficeMatTypeName.Visible = True And txtOfficeMatTypeName.Enabled = True Then
         txtOfficeMatTypeName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If txtOfficeMatTypeName.Text = "" Then
'      Call GetResMsg(0, GetMsg(Missing_Data, lblTypeName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If txtOfficeMatTypeName.Visible = True And txtOfficeMatTypeName.Enabled = True Then
'         txtOfficeMatTypeName.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
   Select Case ValidateType
      Case VALIDATE_INSERT
         If Not ChkDupGridData(mCArray, Trim$(txtOfficeMatTypeCode.Text), grdData.ItemCount + 1, GCOL.C_OFFICE_MAT_TYPE_CODE) Then
            Call GetResMsg(0, GetMsg(Duplicate_Data, lblTypeCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtOfficeMatTypeCode.Visible = True And txtOfficeMatTypeCode.Enabled = True Then
               txtOfficeMatTypeCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not ChkDupGridData(mCArray, Trim$(txtOfficeMatTypeName.Text), grdData.ItemCount + 1, GCOL.C_OFFICE_MAT_TYPE_CODE) Then
            Call GetResMsg(0, GetMsg(Duplicate_Data, lblTypeName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtOfficeMatTypeName.Visible = True And txtOfficeMatTypeName.Enabled = True Then
               txtOfficeMatTypeName.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      Case VALIDATE_UPDATE
         If Not ChkDupGridData(mCArray, Trim$(txtOfficeMatTypeCode.Text), grdData.row, GCOL.C_OFFICE_MAT_TYPE_CODE) Then
            Call GetResMsg(0, GetMsg(Duplicate_Data, lblTypeCode.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtOfficeMatTypeCode.Visible = True And txtOfficeMatTypeCode.Enabled = True Then
               txtOfficeMatTypeCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
         If Not ChkDupGridData(mCArray, Trim$(txtOfficeMatTypeName.Text), grdData.row, GCOL.C_OFFICE_MAT_TYPE_CODE) Then
            Call GetResMsg(0, GetMsg(Duplicate_Data, lblTypeName.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtOfficeMatTypeName.Visible = True And txtOfficeMatTypeName.Enabled = True Then
               txtOfficeMatTypeName.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
   End Select

ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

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

Private Sub ClearField()
On Error GoTo ErrHandle
   
   txtOfficeMatTypeCode.Text = ""
   txtOfficeMatTypeName.Text = ""
   
   txtRemark.Text = ""
   
   txtCreateUser.Text = ""
   txtCreateDate.Text = ""
   txtUpdateUser.Text = ""
   txtUpdateDate.Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub FillData()
On Error GoTo ErrHandle

   If grdData.row = 0 Then GoTo BEFORE_EXIT

   txtOfficeMatTypeCode.Text = mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_CODE)
   txtOfficeMatTypeName.Text = mCArray(grdData.row, GCOL.C_OFFICE_MAT_TYPE_NAME)
   txtRemark.Text = mCArray(grdData.row, GCOL.C_REMARK)

   txtCreateUser.Text = mCArray(grdData.row, GCOL.C_CREATE_USER)
   txtCreateDate.Text = mCArray(grdData.row, GCOL.C_CREATE_DATE)
   
   txtUpdateUser.Text = mCArray(grdData.row, GCOL.C_UPDATE_USER)
   txtUpdateDate.Text = mCArray(grdData.row, GCOL.C_UPDATE_DATE)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call OnClickChkTofile
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OnClickChkTofile()
On Error GoTo ErrHandle

'   Select Case chkToFile.value
'      Case CHK_FALSE
'         txtToFile.Text = ""
'         txtToFile.Enabled = False
'         cmdToFile.Enabled = False
'      Case CHK_TRUE
'         txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
'         txtToFile.Enabled = True
'         cmdToFile.Enabled = True
'   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "OnClickChkTofile")
   Err.Raise gErrhandler.LastErrNo, "OnClickChkTofile", gErrhandler.LastErrMsg
End Sub

Private Sub ctlPrintSearch_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   ctlPrintSearch.ReportCondition = ""
   
   ctlPrintSearch.UseDefault = False
   ctlPrintSearch.AdjustFormat = "|0.90|0.90"
   ctlPrintSearch.NotShowCondition = True
   ctlPrintSearch.PrintOnlyVisible = True
   ctlPrintSearch.Orientation = orPortrait
   ctlPrintSearch.FontSize = 10
   ctlPrintSearch.MarginLeft = 700
   ctlPrintSearch.MarginRight = 700
   ctlPrintSearch.GridData = grdData
   ctlPrintSearch.DGrd = mCGridEx
   ctlPrintSearch.GridArr = mCArray
   ctlPrintSearch.ReportName = TITLE_NAME
   ctlPrintSearch.SCREEN_NO = SCREEN_ID
   ctlPrintSearch.PrintColumn = GCOL.C_COUNT
   Call ctlPrintSearch.ReadyPrint

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ctlPrintSearch_BeforePrint")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'------------------------ GRD EVENT ------------------------

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   Call FillData

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'------------------------ TRANSACTION BUTTON ------------------------

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   Call ClearField

   MainMode = Add
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   txtOfficeMatTypeCode.SetFocus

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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not LoadData(False) Then
      MainMode = Initial
   Else
      MainMode = Ready
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "ประเภทวัสดุสำนักงาน"), _
         vbYesNo + vbQuestion + vbDefaultButton2, _
         MSG_TITLE_QUESTION) = vbNo _
         Then GoTo BEFORE_EXIT
   
   If Not DeleteData Then GoTo BEFORE_EXIT
   If Not LoadData(False) Then
      MainMode = Initial
   Else
      MainMode = Ready
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   MainMode = Edit
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   txtOfficeMatTypeCode.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
Dim sMatTypeCode As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   sMatTypeCode = Trim$(txtOfficeMatTypeCode.Text)
   
   If MainMode = Add Then
      If Not ValidateData(VALIDATE_INSERT) Then GoTo BEFORE_EXIT
      If Not InsertData Then GoTo BEFORE_EXIT
   ElseIf MainMode = Edit Then
      If Not ValidateData(VALIDATE_UPDATE) Then GoTo BEFORE_EXIT
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      MainMode = Initial
   Else
      MainMode = Ready
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   grdData.row = mCArray.FindPattern(GCOL.C_OFFICE_MAT_TYPE_CODE, sMatTypeCode)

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSSA04
   Set frm = New frmEMSSA04

   Load frm
   frm.Show vbModal
   
   If frm.P_SELECTED Then
      
      grdData.row = mCArray.FindPattern(GCOL.C_OFFICE_MAT_TYPE_ID, frm.P_MAT_TYPE_ID)
      
   End If
   
   Unload frm
   Set frm = Nothing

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

'------------------------ FORM EVENT ------------------------

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREEN_ID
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
   
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"

   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call InitCtrlProperty
   
   If Not LoadData(False) Then
      MainMode = Initial
   Else
      MainMode = Ready
   End If
   
   Call SetMode(Me, MainMode)
   Call SetLocalMode(MainMode)
   
   OnClickChkTofile
   
   SendKeys "{TAB}"
   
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
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmEMSSA03 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
   
   Call DoExit
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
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
