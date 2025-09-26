VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS179 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   15
      Top             =   -90
      Width           =   11715
      Begin VB.CheckBox chkStatus 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ใช้งาน"
         Height          =   285
         Left            =   2550
         TabIndex        =   3
         Top             =   5580
         Width           =   825
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   60
         TabIndex        =   16
         Top             =   6180
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   135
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
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   135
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
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   135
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
            Left            =   9540
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   135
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
            Left            =   5640
            TabIndex        =   20
            Top             =   180
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8580
            TabIndex        =   19
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   18
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   17
            Top             =   180
            Width           =   555
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3945
         Left            =   270
         TabIndex        =   9
         Top             =   360
         Width           =   11130
         _ExtentX        =   19632
         _ExtentY        =   6959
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
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   4
         Column(1)       =   "frmEMSS179.frx":0000
         Column(2)       =   "frmEMSS179.frx":0154
         Column(3)       =   "frmEMSS179.frx":02AC
         Column(4)       =   "frmEMSS179.frx":03D0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS179.frx":0518
         FormatStyle(2)  =   "frmEMSS179.frx":05F8
         FormatStyle(3)  =   "frmEMSS179.frx":0754
         FormatStyle(4)  =   "frmEMSS179.frx":0804
         FormatStyle(5)  =   "frmEMSS179.frx":08B8
         FormatStyle(6)  =   "frmEMSS179.frx":0990
         FormatStyle(7)  =   "frmEMSS179.frx":0A48
         ImageCount      =   0
         PrinterProperties=   "frmEMSS179.frx":0A68
      End
      Begin EMS.SmartTextBox txtLockReasonCode 
         Height          =   315
         Left            =   2550
         TabIndex        =   0
         Top             =   4500
         Width           =   525
         _ExtentX        =   926
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtLockReasonName 
         Height          =   315
         Left            =   2550
         TabIndex        =   1
         Top             =   4860
         Width           =   7935
         _ExtentX        =   13996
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
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   2550
         TabIndex        =   2
         Top             =   5220
         Width           =   7965
         _ExtentX        =   14049
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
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
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1140
         TabIndex        =   24
         Top             =   5580
         Width           =   1320
      End
      Begin VB.Label lblLockReasonName 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อสาเหตุการ Lock"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   1140
         TabIndex        =   23
         Top             =   4860
         Width           =   1320
      End
      Begin VB.Label lblLockReasonCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสสาเหตุการ Lock"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1050
         TabIndex        =   22
         Top             =   4500
         Width           =   1410
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1140
         TabIndex        =   21
         Top             =   5220
         Width           =   1320
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   4
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   5
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   6
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   7
      Top             =   6740
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   8
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   14
      Top             =   6740
      Visible         =   0   'False
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS179"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "frmEMSS179"
Private Const SCREEN_ID As String = "EMSS179"
Private Const TITLE_NAME As String = "ข้อมูลสาเหตุการ Lock"

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private iMode As Enum_ScrMode

Private Const CONST_COL_COUNT = 9

Private Enum COL
   Lock_Reason_Code = 0
   Lock_Reason_Name = 1
   Remark = 2
   Status = 3
   Create_User = 4
   Create_Date = 5
   Update_User = 6
   Update_Date = 7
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
   
   chkStatus.value = False
   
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
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   
   If Trim$(txtLockReasonCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblLockReasonCode.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtLockReasonCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtLockReasonCode.Text) Or Len(Trim$(txtLockReasonCode.Text)) < 1 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblLockReasonCode.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtLockReasonCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtLockReasonName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblLockReasonName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtLockReasonName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGrid(ByVal pCode As String)
On Error GoTo ErrHandle
   
   Dim i As Long
   For i = 1 To mCArray.ItemCount
      If pCode = mCArray.data(i, COL.Lock_Reason_Code) Then
         grdData.row = i
         
         txtLockReasonCode.Text = mCArray.data(i, COL.Lock_Reason_Code)
         txtLockReasonName.Text = mCArray.data(i, COL.Lock_Reason_Name)
         txtRemark.Text = mCArray.data(i, COL.Remark)
   
         If mCArray.data(i, COL.Status) = ACTIVE_NAME Then
            chkStatus.value = 1
         Else
            chkStatus.value = 0
         End If
         
         txtCreateUser.Text = mCArray.data(i, COL.Create_User)
         txtCreateDate.Text = mCArray.data(i, COL.Create_Date)
         txtUpdateUser.Text = mCArray.data(i, COL.Update_User)
         txtUpdateDate.Text = mCArray.data(i, COL.Update_Date)
         
         Exit For
      End If
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_Focus_Grid")
   Err.Raise gErrhandler.LastErrNo, "Set_Focus_Grid", gErrhandler.LastErrMsg
End Sub

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสสาเหตุการ Lock", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อสาเหตุการ Lock", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้งาน", 2, jgexAlignCenter)
   m_TotalWidth = 19

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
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
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long
   
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_LockReasonCode As String
   Dim out_LockReasonName As String
   Dim out_Remark As String
   Dim out_Status As String
   Dim out_CreateUser As String
   Dim out_CreateDate As String
   Dim out_UpdateUser As String
   Dim out_UpdateDate As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_LockReasonCode As Long
   Dim lng_LockReasonName As Long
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
   
   If Not modUtil.CallService(gSaSc, "E1_LstLockReason", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   out_LockReasonCode = SASDGetValue(gSaSc, rcode, "LOCK_REASON_CODE")
   out_LockReasonName = SASDGetValue(gSaSc, rcode, "LOCK_REASON_NAME")
   out_Remark = SASDGetValue(gSaSc, rcode, "REMARK")
   out_Status = SASDGetValue(gSaSc, rcode, "STATUS")
   out_CreateUser = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   out_CreateDate = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   out_UpdateUser = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   out_UpdateDate = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   lng_LockReasonCode = 1
   lng_LockReasonName = 1
   lng_Remark = 1
   lng_Status = 1
   lng_CreateUser = 1
   lng_CreateDate = 1
   lng_UpdateUser = 1
   lng_UpdateDate = 1
   
   For i = 0 To RowCount - 1
      pData(COL.Lock_Reason_Code) = Trim$(GetParam(out_LockReasonCode, lng_LockReasonCode, blnEOF))
      pData(COL.Lock_Reason_Name) = Trim$(GetParam(out_LockReasonName, lng_LockReasonName, blnEOF))
      pData(COL.Remark) = Trim$(GetParam(out_Remark, lng_Remark, blnEOF))
      
      pData(COL.Status) = Trim$(GetParam(out_Status, lng_Status, blnEOF))
      If pData(COL.Status) = ACTIVE_CODE Then
         pData(COL.Status) = ACTIVE_NAME
      Else
         pData(COL.Status) = CANCEL_NAME
      End If
      
      pData(COL.Create_User) = Trim$(GetParam(out_CreateUser, lng_CreateUser, blnEOF))
      pData(COL.Create_Date) = modDate.ThaiDate(Trim$(GetParam(out_CreateDate, lng_CreateDate, blnEOF)))
      pData(COL.Update_User) = Trim$(GetParam(out_UpdateUser, lng_UpdateUser, blnEOF))
      pData(COL.Update_Date) = modDate.ThaiDate(Trim$(GetParam(out_UpdateDate, lng_UpdateDate, blnEOF)))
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

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Code As String
   Dim Name As String
   Dim Remark As String
   Dim Status As String

   SaveData = False

   Code = Trim$(txtLockReasonCode.Text)
   Name = Trim$(txtLockReasonName.Text)
   Remark = Trim$(txtRemark.Text)
   
   If chkStatus.value = 0 Then
      Status = CANCEL_CODE
   Else
      Status = ACTIVE_CODE
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LOCK_REASON_CODE", Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LOCK_REASON_NAME", Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Remark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", Status) Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "E1_InsLockReason", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else: iMode = Edit
      If Not modUtil.CallService(gSaSc, "E1_UpdLockReason", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If
   
   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Code As String

   DeleteData = False
   Code = Trim$(mCArray.data(grdData.RowIndex(grdData.row), COL.Lock_Reason_Code))

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LOCK_REASON_CODE", Code) Then GoTo BEFORE_EXIT
  
   If Not modUtil.CallService(gSaSc, "E1_DelLockReason", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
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

'================================== EVENT ======================================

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
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmEMSS179 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
      
         If grdData.row = -1 Then
            grdData.row = 0
         End If
      
         txtLockReasonCode.Text = mCArray(grdData.row, COL.Lock_Reason_Code)
         txtLockReasonName.Text = mCArray(grdData.row, COL.Lock_Reason_Name)
         txtRemark.Text = mCArray(grdData.row, COL.Remark)
         
         If mCArray(grdData.row, COL.Status) = ACTIVE_NAME Then
            chkStatus.value = 1
         Else
            chkStatus.value = 0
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

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim Code As String
   Code = mCArray(grdData.row, COL.Lock_Reason_Code)
   
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
      cmdAdd.SetFocus
   Else
      iMode = Ready
   End If
   
   Call SetMode(Me, iMode)
   Call ClearField
   Call SetControl(False)
   Call SetFocusGrid(Code)
   
   txtLockReasonCode.enabled = True
   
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Add
   
   Call ClearField
   Call SetControl(True)
   Call SetMode(Me, iMode)
   
   mLock.UnlockUI
   txtLockReasonCode.SetFocus
   chkStatus.value = 1

BEFORE_EXIT:
    
    Exit Sub
ErrHandle:
    mLock.UnlockUI
    Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
    MsgBox gErrhandler.LastErrMsg
    If Not gErrhandler.WriteErrorStackTrace() Then
        MsgBox gErrhandler.ErrorStack
    End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Edit
   
   Call SetControl(True)
   Call SetMode(Me, iMode)
   
   mLock.UnlockUI
   txtLockReasonCode.enabled = False
   txtLockReasonName.SetFocus

BEFORE_EXIT:
    mLock.UnlockUI
    Exit Sub
ErrHandle:
    mLock.UnlockUI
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

   Screen.MousePointer = vbHourglass
   
   Dim Code As String
   Code = Trim$(txtLockReasonCode.Text)

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   
   Call LoadData
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
      Call grdData_RowColChange(grdData.row, 1)
   End If
   
   Call SetFocusGrid(Code)
   Call SetControl(False)
   Call SetMode(Me, iMode)
   
  txtLockReasonCode.enabled = True
  Screen.MousePointer = vbDefault
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Screen.MousePointer = vbHourglass
   
   Dim sRow As String
   sRow = grdData.row
   
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call LoadData
   If Not grdData.ItemCount > 0 Then
      Call ClearField
      iMode = Initial
      mLock.UnlockUI
      cmdAdd.SetFocus
   Else
      grdData.row = sRow
      Call grdData_RowColChange(grdData.row, 1)
      iMode = Ready
   End If
   
   Screen.MousePointer = vbDefault
   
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
