VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS136 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7530
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12210
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7530
   ScaleWidth      =   12210
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   24
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   23
      Top             =   6660
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2790
      TabIndex        =   22
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   21
      Top             =   6660
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   20
      Top             =   6660
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   375
         Left            =   120
         TabIndex        =   10
         Top             =   6240
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   15
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   32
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
            Left            =   3300
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   15
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
            Left            =   6240
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   15
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
            MaxValue        =   0
            MaxLength       =   32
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9300
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   15
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   18
            Top             =   60
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   17
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   16
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   15
            Top             =   60
            Width           =   555
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   1650
         Left            =   240
         TabIndex        =   1
         Top             =   4550
         Width           =   11295
         Begin VB.CheckBox chkStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   255
            Left            =   1920
            TabIndex        =   2
            Top             =   1280
            Width           =   825
         End
         Begin EMS.SmartTextBox txtInsurGrpName 
            Height          =   315
            Left            =   1920
            TabIndex        =   3
            Top             =   560
            Width           =   6855
            _ExtentX        =   12091
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtInsurGrpCode 
            Height          =   315
            Left            =   1920
            TabIndex        =   4
            Top             =   195
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
            Left            =   1920
            TabIndex        =   5
            Top             =   920
            Width           =   6855
            _ExtentX        =   12091
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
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
         Begin VB.Label lblInsurGrpName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่ออัตราเบี้ยประกันภัย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   225
            TabIndex        =   9
            Top             =   555
            Width           =   1545
         End
         Begin VB.Label lblInsurGrpCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสอัตราเบี้ยประกันภัย"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   120
            TabIndex        =   8
            Top             =   195
            Width           =   1635
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียด"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   945
            TabIndex        =   7
            Top             =   920
            Width           =   810
         End
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1335
            TabIndex        =   6
            Top             =   1275
            Width           =   465
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4335
         Left            =   240
         TabIndex        =   19
         Top             =   240
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   7646
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   1
         Column(1)       =   "frmEMSS136.frx":0000
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS136.frx":00C8
         FormatStyle(2)  =   "frmEMSS136.frx":0224
         FormatStyle(3)  =   "frmEMSS136.frx":02D4
         FormatStyle(4)  =   "frmEMSS136.frx":0388
         FormatStyle(5)  =   "frmEMSS136.frx":0460
         FormatStyle(6)  =   "frmEMSS136.frx":0518
         FormatStyle(7)  =   "frmEMSS136.frx":05F8
         ImageCount      =   0
         PrinterProperties=   "frmEMSS136.frx":0618
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10350
      TabIndex        =   25
      Top             =   6660
      Visible         =   0   'False
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS136"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME = "ข้อมูลอัตราเบี้ยประกันภัย"
Private Const MODULE_NAME = "frmEMSS136"
Private Const SCREEN_ID = "EMSS136"

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private iMode As Enum_ScrMode
Private CurrentRow As Long

Private Enum COL
   C_INSUR_GRP_CODE = 0
   C_INSUR_GRP_NAME
   C_REMARK
   C_STATUS
   C_CREATE_USER
   C_CREATE_DATETIME
   C_UPDATE_USER
   C_UPDATE_DATETIME
   C_INSUR_GRP_ID
   C_COUNT
End Enum

'==================================== SUB PROGRAM ==============================

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
   Next obj
   
   chkStatus.value = 1
   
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
         obj.enabled = pFlag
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

   If Trim$(txtInsurGrpCode.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblInsurGrpCode.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtInsurGrpCode.enabled Then
         txtInsurGrpCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtInsurGrpCode.Text) <> 2 Then
      MsgBox GetMsg(Invalid_Data, lblInsurGrpCode.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtInsurGrpCode.enabled Then
         txtInsurGrpCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtInsurGrpName.Text) = "" Then
      MsgBox GetMsg(Missing_Data, lblInsurGrpName.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtInsurGrpName.enabled Then
         txtInsurGrpName.SetFocus
      End If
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

   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   txtInsurGrpCode.Text = mCArray(grdData.row, COL.C_INSUR_GRP_CODE)
   txtInsurGrpName.Text = mCArray(grdData.row, COL.C_INSUR_GRP_NAME)
   txtRemark.Text = mCArray(grdData.row, COL.C_REMARK)
   
   If mCArray(grdData.row, COL.C_STATUS) = ACTIVE_NAME Then
      chkStatus.value = CHK_TRUE
   Else
      chkStatus.value = CHK_FALSE
   End If
   
   txtCreateUser.Text = mCArray(grdData.row, COL.C_CREATE_USER)
   txtCreateDate.Text = mCArray(grdData.row, COL.C_CREATE_DATETIME)
   txtUpdateUser.Text = mCArray(grdData.row, COL.C_UPDATE_USER)
   txtUpdateDate.Text = mCArray(grdData.row, COL.C_UPDATE_DATETIME)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอัตราเบี้ยประกันภัย", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่ออัตราเบี้ยประกันภัย", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 1, jgexAlignCenter)
   m_TotalWidth = 9

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 600)
   Call mCArray.init(COL.C_COUNT)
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
   Dim RowCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   
   LoadData = False

   mCArray.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "E1_LstInsurGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   RowCount = SASDGetValue(gSaSc, rcode, row_count)
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, RowCount, COL.C_COUNT, rcode)
   Call cls.SetValue(COL.C_INSUR_GRP_ID, "INSUR_GRP_ID")
   Call cls.SetValue(COL.C_INSUR_GRP_CODE, "INSUR_GRP_CODE")
   Call cls.SetValue(COL.C_INSUR_GRP_NAME, "INSUR_GRP_NAME")
   Call cls.SetValue(COL.C_REMARK, "REMARK")
   Call cls.SetValue(COL.C_STATUS, "STATUS")
   Call cls.SetValue(COL.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.C_UPDATE_DATETIME, "UPDATE_DATETIME")
   
   For i = 0 To RowCount - 1
      pData(COL.C_INSUR_GRP_ID) = cls.GetValue(COL.C_INSUR_GRP_ID)
      pData(COL.C_INSUR_GRP_CODE) = cls.GetValue(COL.C_INSUR_GRP_CODE)
      pData(COL.C_INSUR_GRP_NAME) = cls.GetValue(COL.C_INSUR_GRP_NAME)
      pData(COL.C_REMARK) = cls.GetValue(COL.C_REMARK)
      pData(COL.C_STATUS) = cls.GetValue(COL.C_STATUS)
      
      If pData(COL.C_STATUS) = ACTIVE_CODE Then
         pData(COL.C_STATUS) = ACTIVE_NAME
      Else
         pData(COL.C_STATUS) = CANCEL_NAME
      End If
      
      pData(COL.C_CREATE_USER) = cls.GetValue(COL.C_CREATE_USER)
      pData(COL.C_CREATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_CREATE_DATETIME))
      pData(COL.C_UPDATE_USER) = cls.GetValue(COL.C_UPDATE_USER)
      pData(COL.C_UPDATE_DATETIME) = ThaiDate(cls.GetValue(COL.C_UPDATE_DATETIME))
      
      mCArray.Add pData
   Next i
   
   LoadData = True
   
BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   grdData.TabIndex = Index
   Index = Index + 1
   txtInsurGrpCode.TabIndex = Index
   Index = Index + 1
   txtInsurGrpName.TabIndex = Index
   Index = Index + 1
   txtRemark.TabIndex = Index
   Index = Index + 1
   chkStatus.TabIndex = Index
   Index = Index + 1
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Code As String
   Dim pMsgDetail  As String
   Dim pMsg As String
   Dim pCode As String

   Dim sINSUR_GRP_ID As String
   Dim sINSUR_GRP_CODE As String
   Dim sINSUR_GRP_NAME As String
   Dim sREMARK As String
   Dim sSTATUS As String

   SaveData = False

   sINSUR_GRP_ID = mCArray(grdData.row, COL.C_INSUR_GRP_ID)
   sINSUR_GRP_CODE = Trim$(txtInsurGrpCode.Text)
   sINSUR_GRP_NAME = Trim$(txtInsurGrpName.Text)
   sREMARK = Trim$(txtRemark.Text)
   
   If chkStatus.value Then
      sSTATUS = ACTIVE_CODE
   Else
      sSTATUS = CANCEL_CODE
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_GRP_CODE", sINSUR_GRP_CODE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_GRP_NAME", sINSUR_GRP_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sREMARK) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sSTATUS) Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "E1_InsInsurGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else: iMode = edit
      If Not SASDAddVar(gSaSc, pSASD, "INSUR_GRP_ID", sINSUR_GRP_ID) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "E1_UpdInsurGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If
   
   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Code As String

   DeleteData = False
   Code = Trim$(mCArray.data(grdData.RowIndex(grdData.row), COL.C_INSUR_GRP_ID))

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "INSUR_GRP_ID", Code) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_DelInsurGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

'================================== EVENT ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call SetTabIndex
   
   Call LoadData
   
   Call SetControl(False)
   
   If grdData.ItemCount > 0 Then
      iMode = Ready
   Else
      iMode = Initial
   End If
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS136 = Nothing
   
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   
   Call SetMode(Me, iMode)
   Call ClearField
   Call SetControl(False)
   Call SetFocusGrid
   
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
   
   If txtInsurGrpCode.enabled Then txtInsurGrpCode.SetFocus
   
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
   
   Call SetMode(Me, iMode)
   Call SetControl(True)
   
   If txtInsurGrpCode.enabled Then txtInsurGrpCode.SetFocus
   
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
   
   Dim sCode As String

   sCode = Trim$(txtInsurGrpCode.Text)

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   
   Call LoadData
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   
   Call SetControl(False)
   Call SetMode(Me, iMode)
   
   grdData.row = mCArray.FindPattern(COL.C_INSUR_GRP_CODE, sCode)
   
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
   If Not grdData.ItemCount > 0 Then
      Call ClearField
      iMode = Initial
   Else
      grdData.row = sRow
'      Call grdData_RowColChange(grdData.row, 1)
      iMode = Ready
   End If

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

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle

   Call SetFocusGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
