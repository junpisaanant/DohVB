VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS298 
   BackColor       =   &H80000014&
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
            Left            =   630
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   75
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   3390
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   75
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   6420
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   75
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   9480
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   75
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   5670
            TabIndex        =   20
            Top             =   75
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8520
            TabIndex        =   19
            Top             =   75
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2730
            TabIndex        =   18
            Top             =   75
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   150
            TabIndex        =   17
            Top             =   75
            Width           =   555
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3945
         Left            =   300
         TabIndex        =   9
         Top             =   150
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS298.frx":0000
         FormatStyle(2)  =   "frmEMSS298.frx":015C
         FormatStyle(3)  =   "frmEMSS298.frx":020C
         FormatStyle(4)  =   "frmEMSS298.frx":02C0
         FormatStyle(5)  =   "frmEMSS298.frx":0398
         FormatStyle(6)  =   "frmEMSS298.frx":0450
         FormatStyle(7)  =   "frmEMSS298.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS298.frx":0550
      End
      Begin EMS.SmartTextBox txtCode 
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
      Begin VB.Label lblName 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Caption         =   "ชื่อประเภทหน่วยงานของผู้เช่า"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   180
         TabIndex        =   23
         Top             =   4860
         Width           =   2280
      End
      Begin VB.Label lblCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000014&
         Caption         =   "รหัสประเภทหน่วยงานของผู้เช่า"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   315
         TabIndex        =   22
         Top             =   4500
         Width           =   2145
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1785
         TabIndex        =   21
         Top             =   5220
         Width           =   675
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
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   14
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
End
Attribute VB_Name = "frmEMSS298"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME As String = "frmEMSS298"
Private Const SCREEN_ID As String = "EMSS298"
Private Const TITLE_NAME As String = "ข้อมูลประเภทหน่วยงานของผู้เช่า"

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEX As CGridEX
Private iMode As Enum_ScrMode

Private Const CONST_COL_COUNT = 9

Private Enum COL
   RENTER_ORG_TYPE_CODE = 0
   RENTER_ORG_TYPE_NAME = 1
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
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   
   If Trim$(txtCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblCode.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(txtCode.Text) <> 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblCode.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtName.SetFocus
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
      If pCode = mCArray.data(i, COL.RENTER_ORG_TYPE_CODE) Then
         grdData.row = i
         
         txtCode.Text = mCArray.data(i, COL.RENTER_ORG_TYPE_CODE)
         txtName.Text = mCArray.data(i, COL.RENTER_ORG_TYPE_NAME)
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

Private Function InitGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทหน่วยงานของผู้เช่า", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทหน่วยงานของผู้เช่า", 6, jgexAlignLeft)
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
   Dim out_Code As String
   Dim out_Name As String
   Dim out_Remark As String
   Dim out_Status As String
   Dim out_CreateUser As String
   Dim out_CreateDate As String
   Dim out_UpdateUser As String
   Dim out_UpdateDate As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_Code As Long
   Dim lng_Name As Long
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
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
'   If Not modUtil.CallService(gSASc, "E2_LstRenterOrgType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
'   If Not modMain.SASDShow_Return_Get(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   
   If Not CallService(gSASc, "E2_LstRenterOrgType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "อัตราล่าสุด") Then
'      mArray.Clear
'      mGridEX.Rebind
      GoTo BEFORE_EXIT
   End If
   
   out_Code = SASDGetValue(gSASc, rcode, "RENTER_ORG_TYPE_CODE")
   out_Name = SASDGetValue(gSASc, rcode, "RENTER_ORG_TYPE_NAME")
   out_Remark = SASDGetValue(gSASc, rcode, "REMARK")
   out_Status = SASDGetValue(gSASc, rcode, "STATUS")
   out_CreateUser = SASDGetValue(gSASc, rcode, "CREATE_USER")
   out_CreateDate = SASDGetValue(gSASc, rcode, "CREATE_DATETIME")
   out_UpdateUser = SASDGetValue(gSASc, rcode, "UPDATE_USER")
   out_UpdateDate = SASDGetValue(gSASc, rcode, "UPDATE_DATETIME")
   RowCount = val(SASDGetValue(gSASc, rcode, ROW_COUNT))
   
   lng_Code = 1
   lng_Name = 1
   lng_Remark = 1
   lng_Status = 1
   lng_CreateUser = 1
   lng_CreateDate = 1
   lng_UpdateUser = 1
   lng_UpdateDate = 1
   
   For i = 0 To RowCount - 1
      pData(COL.RENTER_ORG_TYPE_CODE) = Trim$(GetParam(out_Code, lng_Code, blnEOF))
      pData(COL.RENTER_ORG_TYPE_NAME) = Trim$(GetParam(out_Name, lng_Name, blnEOF))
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
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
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

   Code = Trim$(txtCode.Text)
   Name = Trim$(txtName.Text)
   Remark = Trim$(txtRemark.Text)
   
   If chkStatus.value = 0 Then
      Status = CANCEL_CODE
   Else
      Status = ACTIVE_CODE
   End If
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENTER_ORG_TYPE_CODE", Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENTER_ORG_TYPE_NAME", Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "REMARK", Remark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "STATUS", Status) Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      'Call Service
      If Not CallService(gSASc, "E2_InsRenterOrgType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      'Check Data Return
      If Not SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
'      If Not modUtil.CallService(gSASc, "E2_InsRenterOrgType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
'      If Not modMain.SASDShow_Return_Insert(gSASc, rcode) Then GoTo BEFORE_EXIT
   Else: iMode = edit
      'Call Service
      If Not CallService(gSASc, "E2_UpdRenterOrgType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      'Check Data Return
      If Not SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
'      If Not modUtil.CallService(gSASc, "E2_UpdRenterOrgType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
'      If Not modMain.SASDShow_Return_Update(gSASc, rcode) Then GoTo BEFORE_EXIT
   End If
   
   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Code As String

   DeleteData = False
   Code = Trim$(mCArray.data(grdData.RowIndex(grdData.row), COL.RENTER_ORG_TYPE_CODE))

   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "RENTER_ORG_TYPE_CODE", Code) Then GoTo BEFORE_EXIT
  
   'Call Service
   If Not CallService(gSASc, "E2_DelRenterOrgType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
   'Check Data Return
   If Not SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
  
'   If Not modUtil.CallService(gSASc, "E2_DelRenterOrgType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
'   If Not modMain.SASDShow_Return_Delete(gSASc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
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
   Call InitGrid
   Call LoadData
   
   If grdData.ItemCount > 0 Then
      iMode = Ready
   Else
      iMode = Initial
   End If
   
   Call SetMode(Me, iMode)
   Call SetControl(False)
   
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
   Set frmEMSS298 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub
Private Function HilightGrid()
On Error GoTo ErrHandle
   
   If mCArray Is Nothing Then GoTo BEFORE_EXIT
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT

   If grdData.row = -1 Then
      grdData.row = 0
   End If

   txtCode.Text = mCArray(grdData.row, COL.RENTER_ORG_TYPE_CODE)
   txtName.Text = mCArray(grdData.row, COL.RENTER_ORG_TYPE_NAME)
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
         
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "HilightGrid")
   Err.Raise gErrhandler.LastErrNo, "HilightGrid", gErrhandler.LastErrMsg
End Function
Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   Call HilightGrid
   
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
   
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
      cmdAdd.SetFocus
   Else
      iMode = Ready
      Call HilightGrid
   End If
   
   Call SetMode(Me, iMode)
   Call SetControl(False)
   'Call ClearField
   
   txtCode.Enabled = True
   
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
   Call SetControl(True)
   Call SetMode(Me, iMode)
   Call ClearField
   txtCode.Enabled = True
   txtName.Enabled = True
   txtRemark.Enabled = True
   chkStatus.value = Checked
   
BEFORE_EXIT:
    mLock.UnlockUI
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

   iMode = edit
   Call SetControl(True)
   Call SetMode(Me, iMode)
   txtCode.Enabled = False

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
   Code = Trim$(txtCode.Text)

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
   
   Call SetMode(Me, iMode)
   Call SetControl(False)
   Call SetFocusGrid(Code)
   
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

