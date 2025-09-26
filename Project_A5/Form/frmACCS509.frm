VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS509 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7260
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7260
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   6
      Top             =   6680
      Width           =   1335
   End
   Begin EMS.SmartTextBox txtYear 
      Height          =   315
      Left            =   1260
      TabIndex        =   0
      Top             =   270
      Width           =   765
      _ExtentX        =   1349
      _ExtentY        =   556
      Alignment       =   2
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   16777215
      InputStyle      =   1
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
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6640
      Left            =   0
      TabIndex        =   9
      Top             =   -60
      Width           =   11715
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   13
         Top             =   6000
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9460
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   120
            Width           =   1900
            _ExtentX        =   3360
            _ExtentY        =   556
            Alignment       =   2
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6360
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   17
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8500
            TabIndex        =   16
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   15
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   60
            TabIndex        =   14
            Top             =   120
            Width           =   435
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Height          =   1155
         Left            =   240
         TabIndex        =   10
         Top             =   4860
         Width           =   11235
         Begin VB.CommandButton cmdEdit 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   9750
            TabIndex        =   3
            Top             =   360
            Width           =   1335
         End
         Begin VB.CommandButton cmdAccount 
            Caption         =   "..."
            Height          =   330
            Left            =   3620
            TabIndex        =   5
            Top             =   712
            Width           =   375
         End
         Begin EMS.SmartTextBox txtMapName 
            Height          =   315
            Left            =   3660
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   360
            Width           =   5025
            _ExtentX        =   8864
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtCode 
            Height          =   315
            Left            =   2250
            TabIndex        =   4
            Top             =   720
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   556
            Alignment       =   2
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
         Begin EMS.SmartTextBox txtName 
            Height          =   315
            Left            =   4050
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   720
            Width           =   4635
            _ExtentX        =   8176
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtMapCode 
            Height          =   315
            Left            =   2250
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   360
            Width           =   1365
            _ExtentX        =   2408
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label lblCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายการลงบัญชี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1110
            TabIndex        =   12
            Top             =   420
            Width           =   1050
         End
         Begin VB.Label lblName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จับคู่กับรหัสบัญชีเงินทุน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   525
            TabIndex        =   11
            Top             =   780
            Width           =   1635
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4020
         Left            =   240
         TabIndex        =   2
         Top             =   795
         Width           =   11220
         _ExtentX        =   19791
         _ExtentY        =   7091
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS509.frx":0000
         FormatStyle(2)  =   "frmACCS509.frx":015C
         FormatStyle(3)  =   "frmACCS509.frx":020C
         FormatStyle(4)  =   "frmACCS509.frx":02C0
         FormatStyle(5)  =   "frmACCS509.frx":0398
         FormatStyle(6)  =   "frmACCS509.frx":0450
         FormatStyle(7)  =   "frmACCS509.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS509.frx":0550
      End
      Begin VB.Label lblYear 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   315
         TabIndex        =   22
         Top             =   375
         Width           =   870
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "จัดทำข้อมูล"
      Height          =   375
      Left            =   0
      TabIndex        =   1
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   8
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10350
      TabIndex        =   7
      Top             =   6680
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS509"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS509"
Private Const SCREEN_ID = "ACCS509"
Private Const TITLE_NAME = "การบันทึกตั้งค่าการลงบัญชี"
Private mSCREEN_NO As String

Private iMode As Enum_ScrMode
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mAccID As String

Private mFromWarningPage As Boolean
Private mBudgetYear As String

Private Enum COL
   C_NO = 0
   C_MAP_ACC_CODE
   C_MAP_ACC_NAME
   C_ACC_ID
   C_ACC_CODE
   C_ACC_NAME
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_COUNT
End Enum

Public Property Let P_FROM_WARNING_PAGE(pValue As Boolean)
   mFromWarningPage = pValue
End Property

Public Property Let P_BUDGET_YEAR(pValue As String)
   mBudgetYear = pValue
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
       If TypeOf obj Is SmartTextBox And obj.name <> "txtYear" Then
           obj.Text = ""
       End If
   Next obj

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Locked = Not pFlag
      End If
   Next
   txtYear.Locked = False
   cmdAccount.Enabled = pFlag

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   Dim i As Long
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   i = grdData.row

   txtMapName.Text = mCArray.data(i, COL.C_MAP_ACC_NAME)
   txtCode.Text = mCArray.data(i, COL.C_ACC_CODE)
   txtName.Text = mCArray.data(i, COL.C_ACC_NAME)

   txtCreateUser.Text = mCArray.data(i, COL.C_CREATE_USER)
   txtCreateDate.Text = mCArray.data(i, COL.C_CREATE_DATETIME)
   txtUpdateUser.Text = mCArray.data(i, COL.C_UPDATE_USER)
   txtUpdateDate.Text = mCArray.data(i, COL.C_UPDATE_DATETIME)


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub set_mode(mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case mode
      Case Initial
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         cmdExit.Visible = True
         cmdExit.Enabled = True
         grdData.Enabled = False
         
      Case Add
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         cmdExit.Visible = True
         cmdExit.Enabled = True
         
      Case edit
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         cmdEdit.Visible = True
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         cmdExit.Visible = False
         cmdExit.Enabled = False
         
      Case Ready
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         cmdEdit.Visible = True
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         cmdExit.Visible = True
         cmdExit.Enabled = True
         grdData.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_mode")
   Err.Raise gErrhandler.LastErrNo, "Set_mode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

Dim i As Long

   ValidateData = False
   For i = 1 To grdData.ItemCount
      If Trim$(mCArray.data(i, COL.C_MAP_ACC_NAME)) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblCode.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GoTo BEFORE_EXIT
      End If
      
      
      If Trim$(mCArray.data(i, COL.C_ACC_CODE)) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GoTo BEFORE_EXIT
      End If

      If Trim$(mCArray.data(i, COL.C_ACC_NAME)) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         GoTo BEFORE_EXIT
      End If
            
   Next i
   
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim sBudgetYear As String
   Dim sMapAccCode As String
   Dim sMapAccName As String
   Dim sAccId As String
   Dim sORG_ID As String
   Dim RecordCount As String
   Dim pMsgDetail  As String
   Dim pMsg As String
   Dim pCode As String
   Dim i As Long

   SaveData = False
   sBudgetYear = Trim$(txtYear.Text)
   sORG_ID = gUser.ORG_ID
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT

   If iMode = Add Then
      RecordCount = grdData.ItemCount
      If Not SASDAddVar(gSaSc, pSASD, "RECORD_COUNT", RecordCount) Then GoTo BEFORE_EXIT
      For i = 1 To grdData.ItemCount
         sMapAccCode = Trim$(mCArray.data(i, COL.C_MAP_ACC_CODE))
         sMapAccName = Trim$(mCArray.data(i, COL.C_MAP_ACC_NAME))
         sAccId = Trim$(mCArray.data(i, COL.C_ACC_ID))
               
      
         If Not SASDAddVar(gSaSc, pSASD, "MAP_ACC_CODE[" & i - 1 & "]", sMapAccCode) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "MAP_ACC_NAME[" & i - 1 & "]", sMapAccName) Then GoTo BEFORE_EXIT
         If Not SASDAddVar(gSaSc, pSASD, "ACC_ID[" & i - 1 & "]", sAccId) Then GoTo BEFORE_EXIT
      Next i

      If Not modUtil.CallService(gSaSc, "A5_InsMapAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else: iMode = edit
      sMapAccCode = Trim$(mCArray.data(grdData.row, COL.C_MAP_ACC_CODE))
      If Not SASDAddVar(gSaSc, pSASD, "MAP_ACC_CODE", sMapAccCode) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ACC_ID", txtCode.tag) Then GoTo BEFORE_EXIT
      
      If Not modUtil.CallService(gSaSc, "A5_UpdMapAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If

   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสรายการลงบัญชี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการลงบัญชี", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงบัญชีเงินทุน", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "คู่กับรหัสบัญชี", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชี", 7, jgexAlignLeft)
   
   m_TotalWidth = 22
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.init(COL.C_COUNT)
   
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   grdData.Columns(1).Width = 705


   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional ByRef retCode As Long) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
      
   LoadData = False

   mCArray.Clear
   mCGridEX.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtYear.Text)) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

      
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A5_LstMapAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   retCode = val(gSaSc.SASDGetValue(rcode, "RET_CODE"))
   If retCode = RET_DATA_NOT_FOUND Then
      GoTo BEFORE_EXIT
   Else
      If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, Rowcount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_MAP_ACC_CODE, "MAP_ACC_CODE")
   Call cls.SetValue(COL.C_MAP_ACC_NAME, "MAP_ACC_NAME")
   Call cls.SetValue(COL.C_ACC_ID, "ACC_ID")
   Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(COL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.C_UPDATE_DATETIME, "UPDATE_DATETIME")
   
   For i = 0 To Rowcount - 1
      pData(COL.C_NO) = i + 1
      pData(COL.C_MAP_ACC_CODE) = cls.GetValue(COL.C_MAP_ACC_CODE)
      pData(COL.C_MAP_ACC_NAME) = cls.GetValue(COL.C_MAP_ACC_NAME)
      pData(COL.C_ACC_ID) = cls.GetValue(COL.C_ACC_ID)
      pData(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
      pData(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
      pData(COL.C_CREATE_USER) = cls.GetValue(COL.C_CREATE_USER)
      pData(COL.C_CREATE_DATETIME) = modDate.ThaiDate(cls.GetValue(COL.C_CREATE_DATETIME))
      pData(COL.C_UPDATE_USER) = cls.GetValue(COL.C_UPDATE_USER)
      pData(COL.C_UPDATE_DATETIME) = modDate.ThaiDate(cls.GetValue(COL.C_UPDATE_DATETIME))
      mCArray.Add pData
   Next i


   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function PrepareData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
      
   PrepareData = False

   mCArray.Clear
   mCGridEX.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Len(Trim$(txtYear.Text)) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

      
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Trim$(txtYear.Text)) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A5_PrepareMapAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, Rowcount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_MAP_ACC_CODE, "MAP_ACC_CODE")
   Call cls.SetValue(COL.C_MAP_ACC_NAME, "MAP_ACC_NAME")
   Call cls.SetValue(COL.C_ACC_ID, "ACC_ID")
   Call cls.SetValue(COL.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(COL.C_ACC_NAME, "ACC_NAME")
   
   For i = 0 To Rowcount - 1
      pData(COL.C_NO) = i + 1
      pData(COL.C_MAP_ACC_CODE) = cls.GetValue(COL.C_MAP_ACC_CODE)
      pData(COL.C_MAP_ACC_NAME) = cls.GetValue(COL.C_MAP_ACC_NAME)
      pData(COL.C_ACC_ID) = cls.GetValue(COL.C_ACC_ID)
      pData(COL.C_ACC_CODE) = cls.GetValue(COL.C_ACC_CODE)
      pData(COL.C_ACC_NAME) = cls.GetValue(COL.C_ACC_NAME)
      mCArray.Add pData
   Next i


   mCGridEX.Rebind
   PrepareData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "PrepareData")
   Err.Raise gErrhandler.LastErrNo, "PrepareData", gErrhandler.LastErrMsg
End Function

Private Function GetLookUpData() As Boolean
On Error GoTo ErrHandle

   Dim accId As String
   Dim accCode As String
   Dim accName As String
         
   GetLookUpData = False
   
   
   If Len(Trim$(txtYear.Text)) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Not GetAccountLookup(Trim$(txtYear.Text), Trim$(txtCode.Text), accId, accCode, accName, , "Y") Then
      mLock.UnlockUI
      If txtCode.Visible And txtCode.Enabled Then
         txtCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If

   mAccID = accId
   txtCode.Text = accCode
   txtName.Text = accName
   txtCode.tag = accId
   
   GetLookUpData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetLookUpData")
   Err.Raise gErrhandler.LastErrNo, "GetLookUpData", gErrhandler.LastErrMsg
End Function

Private Sub cmdAccount_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS522
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmACCS522
   frm.BUDGET_YEAR = Trim$(txtYear.Text)
   frm.gSRH_FLAG = "Y"
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtCode.Text = frm.gAcc_code
      txtName.Text = frm.gAcc_name
      txtCode.tag = frm.gAcc_id
      mAccID = frm.gAcc_id
   End If
   mLock.UnlockUI


   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccount_Click")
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
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID

   cmdAdd.tag = "PROCESS"
   cmdEdit.tag = "EDIT"
   
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   Call SetControl(False)
   
   If mFromWarningPage Then
      txtYear.Text = mBudgetYear
      iMode = Add
   Else
      txtYear.Text = gUser.Default_Budget_Year
      iMode = Initial
   End If

   Call set_mode(iMode)
   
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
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
   Set frmACCS509 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_Click()
On Error GoTo ErrHandle
                                                   
   If iMode <> Add Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount < 1 Then
      GoTo BEFORE_EXIT
   End If
   
   If txtCode.Visible And txtCode.Enabled Then
      txtCode.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
      
         If grdData.row = -1 Then
            grdData.row = 0
         End If
         txtMapCode.Text = mCArray(grdData.row, COL.C_MAP_ACC_CODE)
         txtMapName.Text = mCArray(grdData.row, COL.C_MAP_ACC_NAME)
         txtCode.Text = mCArray(grdData.row, COL.C_ACC_CODE)
         txtCode.tag = mCArray(grdData.row, COL.C_ACC_ID)
         txtName.Text = mCArray(grdData.row, COL.C_ACC_NAME)

         txtCreateUser.Text = mCArray(grdData.row, COL.C_CREATE_USER)
         txtCreateDate.Text = mCArray(grdData.row, COL.C_CREATE_DATETIME)
         txtUpdateUser.Text = mCArray(grdData.row, COL.C_UPDATE_USER)
         txtUpdateDate.Text = mCArray(grdData.row, COL.C_UPDATE_DATETIME)
      End If
   End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   If mFromWarningPage Then
      If Not frmACCS531.ReloadData Then
         GoTo BEFORE_EXIT
      End If
   End If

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



Private Sub txtCode_Change()
On Error GoTo ErrHandle
   
   txtName.Text = ""
   txtCode.tag = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   Call GetLookUpData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle

   iMode = Initial

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
      
   Call ClearField
   
   Call SetControl(False)
   Call set_mode(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   
   Dim retCode As Long
   Dim sMsg As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   
   If Not AccValidate_BudgetYear(txtYear.Text, , True) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData(retCode) Then
      If retCode = RET_DATA_NOT_FOUND Then
         sMsg = "ยังไม่ได้จัดทำข้อมูลปีงบประมาณ " & Trim$(txtYear.Text) & vbCrLf & "ต้องการจัดทำหรือไม่"
         If MsgBox(sMsg, vbYesNo + vbQuestion + vbDefaultButton1, MSG_TITLE_QUESTION) = vbYes Then
            Call set_mode(Add)
            GoTo BEFORE_EXIT
         Else
            Call set_mode(Initial)
            GoTo BEFORE_EXIT
         End If
      Else
         GoTo BEFORE_EXIT
      End If
   End If
   
   If grdData.ItemCount > 0 Then
      iMode = Ready
   Else
      iMode = Initial
   End If
   
   Call set_mode(iMode)
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_KeyPress")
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
   
   Call ClearField

   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Not PrepareData Then GoTo BEFORE_EXIT
   
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      grdData.Enabled = True
      iMode = Add
   End If
   
   Call SetFocusGrid
   Call SetControl(True)
   Call set_mode(edit)
   
   txtYear.Locked = False
   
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If iMode = Add Then
      txtYear.Text = ""
   End If
      
         
   If grdData.Rowcount > 0 Then
      iMode = Ready
   Else
      iMode = Initial
   End If
   
   Call set_mode(iMode)
   Call SetControl(False)
   Call SetFocusGrid
      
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   If iMode = Ready Then
      iMode = edit
      Call SetControl(True)
      Call set_mode(iMode)
      grdData.Enabled = False
      cmdEdit.Enabled = False
      txtCode.tag = mCArray(grdData.row, COL.C_ACC_ID)
   ElseIf iMode = Add Then
      If txtName.Text = "" Then
         If Not GetLookUpData Then
            mLock.UnlockUI
            If txtCode.Visible And txtCode.Enabled Then
               txtCode.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If

      mCArray.data(grdData.row, COL.C_ACC_CODE) = txtCode.Text
      mCArray.data(grdData.row, COL.C_ACC_NAME) = txtName.Text
      mCArray.data(grdData.row, COL.C_ACC_ID) = mAccID
      Call mCGridEX.RefreshRowIndex(grdData.row)
      
   End If
   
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
Dim strCode As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   strCode = txtMapCode.Text
   If txtName.Text = "" Then
      If Not GetLookUpData Then
         mLock.UnlockUI
         If txtCode.Visible And txtCode.Enabled Then
            txtCode.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   
   Call LoadData
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
      
   Call SetFocusGrid
   Call SetControl(False)
   Call set_mode(iMode)
   
   txtYear.Locked = False
   grdData.row = mCArray.FindPattern(COL.C_MAP_ACC_CODE, strCode)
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
