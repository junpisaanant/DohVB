VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS501 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7350
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11865
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7350
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8760
      TabIndex        =   10
      Top             =   6680
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6555
      Left            =   0
      TabIndex        =   12
      Top             =   0
      Width           =   11715
      Begin GridEX20.GridEX grdData 
         Height          =   3705
         Left            =   240
         TabIndex        =   1
         Top             =   765
         Width           =   11205
         _ExtentX        =   19764
         _ExtentY        =   6535
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         ColumnAutoResize=   -1  'True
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
         FormatStyle(1)  =   "frmACCS501.frx":0000
         FormatStyle(2)  =   "frmACCS501.frx":015C
         FormatStyle(3)  =   "frmACCS501.frx":020C
         FormatStyle(4)  =   "frmACCS501.frx":02C0
         FormatStyle(5)  =   "frmACCS501.frx":0398
         FormatStyle(6)  =   "frmACCS501.frx":0450
         FormatStyle(7)  =   "frmACCS501.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS501.frx":0550
      End
      Begin VB.ComboBox cboSort 
         Height          =   315
         Left            =   1400
         Style           =   2  'Dropdown List
         TabIndex        =   0
         Top             =   300
         Width           =   2300
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   120
         TabIndex        =   17
         Top             =   6000
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9450
            TabIndex        =   18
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
            TabIndex        =   25
            Top             =   120
            Width           =   675
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   24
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
            TabIndex        =   23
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
            TabIndex        =   22
            Top             =   120
            Width           =   435
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   1530
         Left            =   240
         TabIndex        =   13
         Top             =   4450
         Width           =   11205
         Begin VB.CheckBox ChkStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   255
            Left            =   5040
            TabIndex        =   5
            Top             =   1100
            Value           =   1  'Checked
            Width           =   855
         End
         Begin VB.ComboBox cboGroup 
            Height          =   315
            Left            =   1800
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   1080
            Width           =   2175
         End
         Begin EMS.SmartTextBox txtName 
            Height          =   315
            Left            =   1800
            TabIndex        =   3
            Top             =   700
            Width           =   9000
            _ExtentX        =   15875
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtCode 
            Height          =   315
            Left            =   1800
            TabIndex        =   2
            Top             =   330
            Width           =   1005
            _ExtentX        =   1773
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
            MaxLength       =   10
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
         Begin VB.Label lblGroup 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมวดบัญชี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   960
            TabIndex        =   27
            Top             =   1140
            Width           =   750
         End
         Begin VB.Label lblStatus 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   4440
            TabIndex        =   16
            Top             =   1125
            Width           =   465
         End
         Begin VB.Label lblName 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อบัญชี GFMIS"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   620
            TabIndex        =   15
            Top             =   750
            Width           =   1080
         End
         Begin VB.Label lblCode 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสบัญชี GFMIS"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   530
            TabIndex        =   14
            Top             =   370
            Width           =   1170
         End
      End
      Begin VB.Label lblSort 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เรียงข้อมูลตาม"
         Height          =   195
         Left            =   225
         TabIndex        =   26
         Top             =   360
         Width           =   1100
      End
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   8
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   7
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   6
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10200
      TabIndex        =   9
      Top             =   6680
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10200
      TabIndex        =   11
      Top             =   6680
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS501"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS501"
Private Const SCREEN_ID = "ACCS501"
Private Const TITLE_NAME = "ข้อมูลรหัสบัญชี GFMIS"
Private iMode As Enum_ScrMode

Private mCGridEX As CGridEX
Private mCArray As CgrdArray


Private Enum COL
   GFMIS_ACC_ID = 0
   ACC_CATEGORY_ID
   GFMIS_ACC_CODE
   GFMIS_ACC_NAME
   ACC_CATEGORY_NAME
   Status
   Create_User
   Create_Date
   Update_User
   Update_Date
   count
End Enum


'=================================== SUB PROGRAMS ===================================
Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         obj.Text = ""
      End If
      If (TypeOf obj Is CheckBox) Then
         obj.value = 1
      End If
   Next obj
   
   cboGroup.listindex = -1
   cboSort.listindex = 0
   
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

      If TypeOf obj Is CheckBox Then
         obj.Enabled = pFlag
      End If
      
      If TypeOf obj Is ComboBox Then
         obj.Enabled = pFlag
      End If
      
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
   
   Dim i As Long
   
   If Trim$(txtCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblCode.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtCode.Visible And txtCode.Enabled Then txtCode.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   If Trim$(txtName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtName.Visible And txtName.Enabled Then txtName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboGroup.listindex < 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblGroup.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboGroup.Visible And cboGroup.Enabled Then cboGroup.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If iMode = edit Then
      i = grdData.row
   ElseIf iMode = Add Then
      i = 0
   End If
   
   If Not ChkDupGridData(mCArray, txtCode.Text, i, COL.GFMIS_ACC_CODE, lblCode.Caption) Then
      mLock.UnlockUI
      If txtCode.Visible And txtCode.Enabled Then txtCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not ChkDupGridData(mCArray, txtName.Text, i, COL.GFMIS_ACC_NAME, lblName.Caption) Then
      mLock.UnlockUI
      If txtName.Visible And txtName.Enabled Then txtName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Sub SetFocusGrid()
On Error GoTo ErrHandle

   Dim i As Long
   
   i = grdData.row
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT

   txtCode.Text = mCArray.data(i, COL.GFMIS_ACC_CODE)
   txtName.Text = mCArray.data(i, COL.GFMIS_ACC_NAME)
   cboGroup.Text = mCArray.data(i, COL.ACC_CATEGORY_NAME)

   If mCArray.data(i, COL.Status) = ACTIVE_NAME Then
      ChkStatus.value = 1
   Else
      ChkStatus.value = 0
   End If

   txtCreateUser.Text = mCArray.data(i, COL.Create_User)
   txtCreateDate.Text = mCArray.data(i, COL.Create_Date)
   txtUpdateUser.Text = mCArray.data(i, COL.Update_User)
   txtUpdateDate.Text = mCArray.data(i, COL.Update_Date)
   
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงบัญชี", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงหมวดบัญชี", 0, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสบัญชี GFMIS", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญชี GFMIS", 11, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมวดบัญชี", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   m_TotalWidth = 22
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   
    grdData.Columns(1).Width = 0
    grdData.Columns(2).Width = 0
    grdData.Columns(3).Width = 1980
    grdData.Columns(4).Width = 5445
    grdData.Columns(5).Width = 1710
    grdData.Columns(6).Width = 1485


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   
   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim pData(COL.count) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   LoadData = False

   mCArray.Clear
   mCGridEX.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If cboSort.listindex = 0 Then
      If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", 1) Then GoTo BEFORE_EXIT
   ElseIf cboSort.listindex = 1 Then
      If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "ORDER_BY", 2) Then GoTo BEFORE_EXIT
   End If

   If Not modUtil.CallService(gSaSc, "A5_LstGfmisAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   Set cls = New clsPipeData
   
   Call cls.init(gSaSc, columnpipe, rowCount, COL.count, rcode)
   Call cls.SetValue(COL.GFMIS_ACC_ID, "GFMIS_ACC_ID")
   Call cls.SetValue(COL.ACC_CATEGORY_ID, "ACC_CATEGORY_ID")
   Call cls.SetValue(COL.GFMIS_ACC_CODE, "GFMIS_ACC_CODE")
   Call cls.SetValue(COL.GFMIS_ACC_NAME, "GFMIS_ACC_NAME")
   Call cls.SetValue(COL.ACC_CATEGORY_NAME, "ACC_CATEGORY_NAME")
   Call cls.SetValue(COL.Status, "STATUS")
   Call cls.SetValue(COL.Create_User, "CREATE_USER")
   Call cls.SetValue(COL.Create_Date, "CREATE_DATETIME")
   Call cls.SetValue(COL.Update_User, "UPDATE_USER")
   Call cls.SetValue(COL.Update_Date, "UPDATE_DATETIME")

   For i = 0 To rowCount - 1
      pData(COL.GFMIS_ACC_ID) = cls.GetValue(COL.GFMIS_ACC_ID)
      pData(COL.ACC_CATEGORY_ID) = cls.GetValue(COL.ACC_CATEGORY_ID)
      pData(COL.GFMIS_ACC_CODE) = cls.GetValue(COL.GFMIS_ACC_CODE)
      pData(COL.GFMIS_ACC_NAME) = cls.GetValue(COL.GFMIS_ACC_NAME)
      pData(COL.ACC_CATEGORY_NAME) = cls.GetValue(COL.ACC_CATEGORY_NAME)
      
      pData(COL.Status) = cls.GetValue(COL.Status)
      If pData(COL.Status) = ACTIVE_CODE Then
         pData(COL.Status) = ACTIVE_NAME
      Else
         pData(COL.Status) = CANCEL_NAME
      End If

      pData(COL.Create_User) = cls.GetValue(COL.Create_User)
      pData(COL.Create_Date) = modDate.ThaiDate(cls.GetValue(COL.Create_Date))
      pData(COL.Update_User) = cls.GetValue(COL.Update_User)
      pData(COL.Update_Date) = modDate.ThaiDate(cls.GetValue(COL.Update_Date))
      mCArray.Add pData
   Next i


   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "loadData")
   Err.Raise gErrhandler.LastErrNo, "loadData", gErrhandler.LastErrMsg
End Function

Private Sub LoadComboData()
On Error GoTo ErrHandle


'************* ACCOUNT CATEGORY *************
   cboGroup.AddItem "สินทรัพย์"
   cboGroup.AddItem "หนี้สิน"
   cboGroup.AddItem "ทุน"
   cboGroup.AddItem "รายได้"
   cboGroup.AddItem "ค่าใช้จ่าย"

'************ ORDER BY ************

   cboSort.AddItem ("รหัสบัญชี GFMIS")
   cboSort.AddItem ("ชื่อบัญชี GFMIS")


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboData")
   Err.Raise gErrhandler.LastErrNo, "LoadComboData", gErrhandler.LastErrMsg
End Sub

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim GfmisAccID As String
   Dim accCategoryId As String
   Dim GfmisAccCode As String
   Dim GfmisAccName As String
   Dim Status As String
   Dim sOrg_ID As String
   Dim i As Long

   SaveData = False

   GfmisAccCode = Trim$(txtCode.Text)
   GfmisAccName = Trim$(txtName.Text)
   sOrg_ID = gUser.ORG_ID
   
   accCategoryId = cboGroup.listindex + 1

   If ChkStatus.value = 0 Then
      Status = CANCEL_CODE
   Else
      Status = ACTIVE_CODE
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GFMIS_ACC_CODE", GfmisAccCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GFMIS_ACC_NAME", GfmisAccName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ACC_CATEGORY_ID", accCategoryId) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", Status) Then GoTo BEFORE_EXIT

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A5_InsGfmisAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else: iMode = edit
      GfmisAccID = Trim$(mCArray.data(grdData.RowIndex(grdData.row), COL.GFMIS_ACC_ID))
      If Not SASDAddVar(gSaSc, pSASD, "GFMIS_ACC_ID", GfmisAccID) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A5_UpdGfmisAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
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

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Code As String
   Dim sOrg_ID As String

   DeleteData = False
   Code = Trim$(mCArray.data(grdData.row, COL.GFMIS_ACC_ID))
   sOrg_ID = gUser.ORG_ID

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "GFMIS_ACC_ID", Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A5_DelGfmisAccount", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

'=================================== EVENTS ===================================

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
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   
   Call InitForm_Style(Me, True, True)
   
   Call initGrid
   Call LoadComboData
   cboSort.listindex = 0
   Call LoadData
   
   Call SetControl(False)
   
   If grdData.ItemCount > 0 Then
      Call SetFocusGrid
      iMode = Ready
   Else
      iMode = initial
   End If
   
   cboSort.Enabled = True
   
   Call SetMode(Me, iMode)
   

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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS501 = Nothing
   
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


Private Sub grdData_RowColChange(ByVal lastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

Dim aa As String

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
      
         If grdData.row = -1 Then
            grdData.row = 0
         End If
      
         txtCode.Text = mCArray(grdData.row, COL.GFMIS_ACC_CODE)
         txtName.Text = mCArray(grdData.row, COL.GFMIS_ACC_NAME)
         cboGroup.listindex = mCArray(grdData.row, COL.ACC_CATEGORY_ID) - 1


         If mCArray(grdData.row, COL.Status) = ACTIVE_NAME Then
            ChkStatus.value = 1
         Else
            ChkStatus.value = 0
         End If

         txtCreateUser.Text = mCArray(grdData.row, COL.Create_User)
         txtCreateDate.Text = mCArray(grdData.row, COL.Create_Date)
         txtUpdateUser.Text = mCArray(grdData.row, COL.Update_User)
         txtUpdateDate.Text = mCArray(grdData.row, COL.Update_Date)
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


'=================================== BUTTONS ===================================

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   If Not grdData.rowCount > 0 Then
      Call ClearField
      iMode = initial
   Else
      Call SetFocusGrid
      iMode = Ready
   End If
   
   Call SetMode(Me, iMode)
   Call SetControl(False)
   
   cboSort.Enabled = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle


   iMode = Add
   
   Call SetMode(Me, iMode)
   Call ClearField
   Call SetControl(True)
   
   cboSort.Enabled = False
   If txtCode.Visible And txtCode.Enabled Then txtCode.SetFocus
   ChkStatus.value = 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle


   iMode = edit
   
   Call SetControl(True)
   Call SetMode(Me, iMode)
   
   If txtCode.Visible And txtCode.Enabled Then txtCode.SetFocus
   cboSort.Enabled = False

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
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim gfmisCode As String

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then
      If Not mLock Is Nothing Then mLock.UnlockUI
      If txtCode.Visible And txtCode.Enabled Then txtCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   gfmisCode = txtCode.Text
   If iMode = Add Then
      Call LoadData
   ElseIf iMode = edit Then
      mCArray.data(grdData.row, COL.GFMIS_ACC_CODE) = txtCode.Text
      mCArray.data(grdData.row, COL.GFMIS_ACC_NAME) = txtName.Text
      mCArray.data(grdData.row, COL.ACC_CATEGORY_NAME) = cboGroup.Text
      If ChkStatus.value Then
         mCArray.data(grdData.row, COL.Status) = ACTIVE_NAME
      Else
         mCArray.data(grdData.row, COL.Status) = CANCEL_NAME
      End If
      Call mCGridEX.RefreshRowIndex(grdData.row)
   End If
   
   If Not grdData.rowCount > 0 Then
      iMode = initial
   Else
      iMode = Ready
   End If
   
   Call SetFocusGrid
   Call SetControl(False)
   Call SetMode(Me, iMode)
   
   
   grdData.row = mCArray.FindPattern(COL.GFMIS_ACC_CODE, gfmisCode)
   
  cboSort.Enabled = True
   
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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
      
   Dim sRow As String
   sRow = grdData.row
   
   Dim sDetail As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call LoadData
   
   If Not grdData.rowCount > 0 Then
      Call ClearField
      iMode = initial
   Else
      iMode = Ready
      Call SetFocusGrid
   End If
   
   Call SetMode(Me, iMode)
      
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

Private Sub cboSort_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If Not LoadData Then GoTo BEFORE_EXIT
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboSort_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCode_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCode)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtName_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtName)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

