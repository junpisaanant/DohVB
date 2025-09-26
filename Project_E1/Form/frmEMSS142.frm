VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS142 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   7740
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11775
   LinkTopic       =   "Form1"
   ScaleHeight     =   7740
   ScaleWidth      =   11775
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   16
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Height          =   1995
         Left            =   120
         TabIndex        =   26
         Top             =   4170
         Width           =   11415
         Begin VB.CommandButton cmdPosition 
            Caption         =   "..."
            Height          =   315
            Left            =   9960
            TabIndex        =   6
            Top             =   900
            Width           =   375
         End
         Begin VB.ComboBox cboOfficerType 
            Height          =   315
            ItemData        =   "frmEMSS142.frx":0000
            Left            =   2640
            List            =   "frmEMSS142.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   920
            Width           =   1815
         End
         Begin VB.CheckBox chkStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   255
            Left            =   2640
            TabIndex        =   8
            Top             =   1635
            Width           =   795
         End
         Begin MSMask.MaskEdBox mskCardID 
            Height          =   315
            Left            =   2640
            TabIndex        =   0
            Top             =   195
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            AllowPrompt     =   -1  'True
            MaxLength       =   17
            Mask            =   "#-####-#####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPosition 
            Height          =   315
            Left            =   5400
            TabIndex        =   5
            Top             =   915
            Width           =   4515
            _ExtentX        =   7964
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtLastName 
            Height          =   315
            Left            =   7215
            TabIndex        =   3
            Top             =   555
            Width           =   3120
            _ExtentX        =   5503
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   40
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
         Begin EMS.SmartTextBox txtFirstName 
            Height          =   315
            Left            =   3960
            TabIndex        =   2
            Top             =   560
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   40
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
         Begin EMS.SmartTextBox txtTitleName 
            Height          =   315
            Left            =   2640
            TabIndex        =   1
            Top             =   560
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            MaxLength       =   15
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
            Left            =   2640
            TabIndex        =   7
            Top             =   1260
            Width           =   7695
            _ExtentX        =   13573
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1920
            TabIndex        =   35
            Top             =   1280
            Width           =   675
         End
         Begin VB.Label lblTitleName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "คำนำหน้า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1920
            TabIndex        =   34
            Top             =   560
            Width           =   675
         End
         Begin VB.Label lblPosition 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4560
            TabIndex        =   33
            Top             =   945
            Width           =   795
         End
         Begin VB.Label lblCardID 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขบัตรประจำตัวประชาชน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   735
            TabIndex        =   32
            Top             =   195
            Width           =   1860
         End
         Begin VB.Label lblFirstName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3720
            TabIndex        =   31
            Top             =   570
            Width           =   195
         End
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2130
            TabIndex        =   30
            Top             =   1635
            Width           =   465
         End
         Begin VB.Label lblLastName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "นามสกุล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   6570
            TabIndex        =   29
            Top             =   555
            Width           =   585
         End
         Begin VB.Label lblOfficerType 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทเจ้าหน้าที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1395
            TabIndex        =   28
            Top             =   915
            Width           =   1200
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   120
         TabIndex        =   17
         Top             =   6120
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   18
            Top             =   150
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   3600
            TabIndex        =   19
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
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
            Left            =   6480
            TabIndex        =   20
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
            Left            =   9480
            TabIndex        =   21
            Top             =   120
            Width           =   1995
            _ExtentX        =   3519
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
         Begin VB.Label Label7 
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8520
            TabIndex        =   25
            Top             =   120
            Width           =   975
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5760
            TabIndex        =   24
            Top             =   120
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2880
            TabIndex        =   23
            Top             =   120
            Width           =   735
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   0
            TabIndex        =   22
            Top             =   120
            Width           =   495
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3945
         Left            =   120
         TabIndex        =   27
         Top             =   240
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   6959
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
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS142.frx":0004
         FormatStyle(2)  =   "frmEMSS142.frx":0160
         FormatStyle(3)  =   "frmEMSS142.frx":0210
         FormatStyle(4)  =   "frmEMSS142.frx":02C4
         FormatStyle(5)  =   "frmEMSS142.frx":039C
         FormatStyle(6)  =   "frmEMSS142.frx":0454
         FormatStyle(7)  =   "frmEMSS142.frx":0534
         ImageCount      =   0
         PrinterProperties=   "frmEMSS142.frx":0554
      End
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4200
      TabIndex        =   12
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2790
      TabIndex        =   11
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1395
      TabIndex        =   10
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   9
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   13
      Top             =   6705
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   14
      Top             =   6705
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   15
      Top             =   6705
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS142"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS142"
Private Const SCREEN_ID = "EMSS142"
Private Const TITLE_NAME = "ข้อมูลทะเบียนรายชื่อเจ้าหน้าที่"

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private DataSet As CgrdArray
Private mCGridEX As CGridEX
Private iMode As Enum_ScrMode

Private PositionCode As String
Private PositionStatus As String

Private Const CONST_COL_COUNT = 17
Private Const CONST_COL_FULLNAME = 2

Private Enum col
   Item = 0
   Card_ID
   FullName
   Officer_Type
   Position_Name
   Status
   'Hide Grid
   Org_ID
   T_Name
   First_Name
   Last_Name
   Position_Code
   Remark
   Create_User
   Create_Date
   Update_User
   Update_Date
   Officer_ID
End Enum

'==================================== SUB PROGRAM ==============================

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   
      If TypeOf obj Is CheckBox Then
         obj.value = False
      End If
   Next obj

   mskCardID.Text = gConstCardIDFormat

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
      
      If TypeOf obj Is ComboBox Then
         obj.enabled = pFlag
         End If
         
      If TypeOf obj Is MaskEdBox Then
         obj.enabled = pFlag
      End If
         
      If TypeOf obj Is CheckBox Then
         obj.enabled = pFlag
      End If
   Next
   
   cmdPosition.enabled = pFlag
   cboOfficerType.enabled = pFlag
   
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
   
   If Not modUtil.Validate_MskCardId(mskCardID, True, lblCardID.Caption) Then
      mLock.UnlockUI
      mskCardID.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtTitleName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblTitleName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtTitleName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If IsNumeric(txtTitleName.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblTitleName.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtTitleName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtFirstName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblFirstName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtFirstName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If IsNumeric(txtFirstName.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblFirstName.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtFirstName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtLastName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblLastName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtLastName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If IsNumeric(txtLastName.Text) Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblLastName.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtLastName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboOfficerType.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblOfficerType.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboOfficerType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtPosition.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblPosition.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cmdPosition.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If PositionStatus = CANCEL_NAME Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อตำแหน่งที่เลือกมีสถานะยกเลิก", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cmdPosition.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGrid(ByVal pCardID As String)
On Error GoTo ErrHandle

   Dim i As Long
   For i = 1 To mCArray.ItemCount
      If pCardID = mCArray.data(i, col.Card_ID) Then
         grdData.row = i

         mskCardID.Text = mCArray.data(i, col.Card_ID)
         txtTitleName.Text = mCArray.data(i, col.T_Name)
         txtFirstName.Text = mCArray.data(i, col.First_Name)
         txtLastName.Text = mCArray.data(i, col.Last_Name)

         Select Case mCArray.data(i, col.Officer_Type)
            Case modConstants.GOV_OFFICER_NAME: cboOfficerType.listindex = 0
            Case modConstants.CON_OFFICER_NAME: cboOfficerType.listindex = 1
            Case modConstants.EMP_OFFICER_NAME: cboOfficerType.listindex = 2
            Case modConstants.TEMP_OFFICER_NAME: cboOfficerType.listindex = 3
         End Select

         txtPosition.Text = mCArray.data(i, col.Position_Name)
         txtRemark.Text = mCArray.data(i, col.Remark)

         If mCArray.data(i, col.Status) = ACTIVE_NAME Then
            chkStatus.value = 1
         Else
            chkStatus.value = 0
         End If

         txtCreateUser.Text = mCArray.data(i, col.Create_User)
         txtCreateDate.Text = mCArray.data(i, col.Create_Date)
         txtUpdateUser.Text = mCArray.data(i, col.Update_User)
         txtUpdateDate.Text = mCArray.data(i, col.Update_Date)
         
         Exit For
      End If
   Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocus")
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขบัตรประจำตัวประชาชน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อ - สกุล", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเจ้าหน้าที่", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อตำแหน่ง", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 2, jgexAlignCenter)

   m_TotalWidth = 19

   Call modUtil.CrateGrid(grdData, m_GXColumns, m_TotalWidth, 600)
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

Private Sub LoadComboData()
On Error GoTo ErrHandle

   cboOfficerType.AddItem ("ข้าราชการ")
   cboOfficerType.AddItem ("พนักงานราชการ")
   cboOfficerType.AddItem ("ลูกจ้างประจำ")
   cboOfficerType.AddItem ("ลูกจ้างชั่วคราว")
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadComboData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long
   
   Dim Org_ID As String
   Dim FirstName As String
   Dim LastName As String
   Dim Position As String
   Dim OfficerType As String

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_OfficerID As String
   Dim out_CardID As String
   Dim out_Org_ID As String
   Dim out_TitleName As String
   Dim out_FirstName As String
   Dim out_LastName As String
   Dim out_OfficerType As String
   Dim out_PositionCode As String
   Dim out_PositionName As String
   Dim out_Remark As String
   Dim out_STATUS As String
   Dim out_CreateUser As String
   Dim out_CreateDate As String
   Dim out_UpdateUser As String
   Dim out_UpdateDate As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_OfficerID As Long
   Dim lng_CardID As Long
   Dim lng_Org_ID As Long
   Dim lng_TitleName As Long
   Dim lng_FirstName As Long
   Dim lng_LastName As Long
   Dim lng_OfficerType As Long
   Dim lng_PositionCode As Long
   Dim lng_PositionName As Long
   Dim lng_Remark As Long
   Dim lng_STATUS As Long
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
   
   Org_ID = gUser.Org_ID
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "E1_LstOfficer", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_OfficerID = SASDGetValue(gSaSc, rcode, "OFFICER_ID")
   out_CardID = SASDGetValue(gSaSc, rcode, "CARD_ID")
   out_Org_ID = SASDGetValue(gSaSc, rcode, "ORG_ID")
   out_TitleName = SASDGetValue(gSaSc, rcode, "TITLE_NAME")
   out_FirstName = SASDGetValue(gSaSc, rcode, "FIRST_NAME")
   out_LastName = SASDGetValue(gSaSc, rcode, "LAST_NAME")
   out_OfficerType = SASDGetValue(gSaSc, rcode, "OFFICER_TYPE")
   out_PositionCode = SASDGetValue(gSaSc, rcode, "POS_CODE")
   out_PositionName = SASDGetValue(gSaSc, rcode, "POS_NAME")
   out_Remark = SASDGetValue(gSaSc, rcode, "REMARK")
   out_STATUS = SASDGetValue(gSaSc, rcode, "STATUS")
   out_CreateUser = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   out_CreateDate = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   out_UpdateUser = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   out_UpdateDate = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   RowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   lng_OfficerID = 1
   lng_CardID = 1
   lng_Org_ID = 1
   lng_TitleName = 1
   lng_FirstName = 1
   lng_LastName = 1
   lng_OfficerType = 1
   lng_PositionCode = 1
   lng_PositionName = 1
   lng_Remark = 1
   lng_STATUS = 1
   lng_CreateUser = 1
   lng_CreateDate = 1
   lng_UpdateUser = 1
   lng_UpdateDate = 1
   
   For i = 0 To RowCount - 1
      pData(col.Item) = i + 1
      pData(col.Card_ID) = FormatCardId(Trim$(GetParam(out_CardID, lng_CardID, blnEOF)))
      pData(col.Org_ID) = Trim$(GetParam(out_Org_ID, lng_Org_ID, blnEOF))
      pData(col.T_Name) = Trim$(GetParam(out_TitleName, lng_TitleName, blnEOF))
      pData(col.First_Name) = Trim$(GetParam(out_FirstName, lng_FirstName, blnEOF))
      pData(col.Last_Name) = Trim$(GetParam(out_LastName, lng_LastName, blnEOF))
      
      pData(col.FullName) = modUtil.FormatFullName(pData(col.T_Name), pData(col.First_Name), pData(col.Last_Name))
      
      pData(col.Officer_Type) = Trim$(GetParam(out_OfficerType, lng_OfficerType, blnEOF))
      Select Case pData(col.Officer_Type)
         Case "G": pData(col.Officer_Type) = modConstants.GOV_OFFICER_NAME
         Case "C": pData(col.Officer_Type) = modConstants.CON_OFFICER_NAME
         Case "E": pData(col.Officer_Type) = modConstants.EMP_OFFICER_NAME
         Case "T": pData(col.Officer_Type) = modConstants.TEMP_OFFICER_NAME
      End Select
      
      pData(col.Position_Code) = Trim$(GetParam(out_PositionCode, lng_PositionCode, blnEOF))
      pData(col.Position_Name) = Trim$(GetParam(out_PositionName, lng_PositionName, blnEOF))
      pData(col.Remark) = Trim$(GetParam(out_Remark, lng_Remark, blnEOF))
      
      pData(col.Status) = Trim$(GetParam(out_STATUS, lng_STATUS, blnEOF))
      If pData(col.Status) = ACTIVE_CODE Then
         pData(col.Status) = ACTIVE_NAME
      Else
         pData(col.Status) = CANCEL_NAME
      End If
   
      pData(col.Create_User) = Trim$(GetParam(out_CreateUser, lng_CreateUser, blnEOF))
      pData(col.Create_Date) = modDate.ThaiDate(Trim$(GetParam(out_CreateDate, lng_CreateDate, blnEOF)))
      pData(col.Update_User) = Trim$(GetParam(out_UpdateUser, lng_UpdateUser, blnEOF))
      pData(col.Update_Date) = modDate.ThaiDate(Trim$(GetParam(out_UpdateDate, lng_UpdateDate, blnEOF)))
      
      pData(col.Officer_ID) = Trim$(GetParam(out_OfficerID, lng_OfficerID, blnEOF))
      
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
   Dim pOfficerID As String
   Dim CardID As String
   Dim OrgID As String
   Dim TitleName As String
   Dim FirstName As String
   Dim LastName As String
   Dim OfficerType As String
   Dim Remark As String
   Dim Status As String

   SaveData = False
   
   CardID = Replace(mskCardID.Text, "-", "")
   OrgID = gUser.Org_ID
   TitleName = Trim$(txtTitleName.Text)
   FirstName = Trim$(txtFirstName.Text)
   LastName = Trim$(txtLastName.Text)

   Select Case cboOfficerType.listindex
      Case 0: OfficerType = modConstants.GOV_OFFICER_CODE
      Case 1: OfficerType = modConstants.CON_OFFICER_CODE
      Case 2: OfficerType = modConstants.EMP_OFFICER_CODE
      Case 3: OfficerType = modConstants.TEMP_OFFICER_CODE
   End Select
   
   Remark = Trim$(txtRemark.Text)

   If chkStatus.value = 0 Then
      Status = CANCEL_CODE
   Else
      Status = ACTIVE_CODE
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
    
   If Not SASDAddVar(gSaSc, pSASD, "CARD_ID", CardID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", OrgID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TITLE_NAME", TitleName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FIRST_NAME", FirstName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "LAST_NAME", LastName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFFICER_TYPE", OfficerType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POS_CODE", PositionCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Remark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", Status) Then GoTo BEFORE_EXIT

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "E1_InsOfficer", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else: iMode = edit
      pOfficerID = Trim$(mCArray.data(grdData.RowIndex(grdData.row), col.Officer_ID))
      If Not SASDAddVar(gSaSc, pSASD, "OFFICER_ID", pOfficerID) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "E1_UpdOfficer", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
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
   Dim pOfficerID As String
   'Dim CardID As String
   

   DeleteData = False
   pOfficerID = Trim$(mCArray.data(grdData.RowIndex(grdData.row), col.Officer_ID))
   'CardID = Trim$(mCArray.Data(grdData.RowIndex(grdData.row), COL.Card_ID))
   'CardID = Replace(CardID, "-", "")
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFFICER_ID", pOfficerID) Then GoTo BEFORE_EXIT
   'If Not SASDAddVar(gSaSc, pSASD, "CARD_ID", CardID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_DelOfficer", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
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
   cmdSearch.tag = "SEARCH"
   Call InitForm_Style(Me, True, True)
   Call initGrid

'   Call ClearField
   Call SetControl(False)

   Call LoadComboData
   Call LoadData
   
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
   Set frmEMSS142 = Nothing
   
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
      
         mskCardID.Text = mCArray(grdData.row, col.Card_ID)
         txtTitleName.Text = mCArray(grdData.row, col.T_Name)
         txtFirstName.Text = mCArray(grdData.row, col.First_Name)
         txtLastName.Text = mCArray(grdData.row, col.Last_Name)
         
         Select Case mCArray(grdData.row, col.Officer_Type)
            Case modConstants.GOV_OFFICER_NAME: cboOfficerType.listindex = 0
            Case modConstants.CON_OFFICER_NAME: cboOfficerType.listindex = 1
            Case modConstants.EMP_OFFICER_NAME: cboOfficerType.listindex = 2
            Case modConstants.TEMP_OFFICER_NAME: cboOfficerType.listindex = 3
         End Select
         
         txtPosition.Text = mCArray(grdData.row, col.Position_Name)
         PositionCode = mCArray(grdData.row, col.Position_Code)
         txtRemark.Text = mCArray(grdData.row, col.Remark)
   
         If mCArray(grdData.row, col.Status) = ACTIVE_NAME Then
            chkStatus.value = 1
         Else
            chkStatus.value = 0
         End If

         txtCreateUser.Text = mCArray(grdData.row, col.Create_User)
         txtCreateDate.Text = mCArray(grdData.row, col.Create_Date)
         txtUpdateUser.Text = mCArray(grdData.row, col.Update_User)
         txtUpdateDate.Text = mCArray(grdData.row, col.Update_Date)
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
   Code = mCArray(grdData.row, col.Card_ID)
   
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
      Call ClearField
   Else
      iMode = Ready
   End If
   
   Call SetMode(Me, iMode)
   Call SetControl(False)
   Call SetFocusGrid(Code)
   
   mskCardID.enabled = True
   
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
   mskCardID.SetFocus
   chkStatus.value = 1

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
   
   mLock.UnlockUI
   mskCardID.enabled = True
   mskCardID.SetFocus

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
   
   Dim CardID As String
   CardID = Trim$(mskCardID.Text)
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   
   Call LoadData
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   
   Call SetFocusGrid(CardID)
   Call SetControl(False)
   Call SetMode(Me, iMode)
   
   mskCardID.enabled = True
   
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

'================================== LookUp =====================================

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS143_2
   Set frm = New frmEMSS143_2
   
   Load frm
   frm.Show vbModal
   
   If frm.CardID <> "" Then
      'Call SetFocusGrid(FormatCardId(frm.CardID))
      Call SetFocusGrid(frm.CardID)
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPosition_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS143
   Set frm = New frmEMSS143
   
   Load frm
   frm.Show vbModal
   
   txtPosition.Text = frm.PositionName
   PositionCode = frm.PositionCode
   PositionStatus = frm.PositionStatus

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPosition_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
