VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS505 
   BackColor       =   &H80000014&
   BorderStyle     =   0  'None
   ClientHeight    =   7650
   ClientLeft      =   0
   ClientTop       =   -105
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7650
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8880
      TabIndex        =   28
      Top             =   6630
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   1
      Top             =   6615
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   2
      Top             =   6615
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6600
      Left            =   0
      TabIndex        =   11
      Top             =   0
      Width           =   11715
      Begin GridEX20.GridEX grdData 
         Height          =   3720
         Left            =   250
         TabIndex        =   27
         Top             =   195
         Width           =   11175
         _ExtentX        =   19711
         _ExtentY        =   6562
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
         FormatStyle(1)  =   "frmACCS505.frx":0000
         FormatStyle(2)  =   "frmACCS505.frx":015C
         FormatStyle(3)  =   "frmACCS505.frx":020C
         FormatStyle(4)  =   "frmACCS505.frx":02C0
         FormatStyle(5)  =   "frmACCS505.frx":0398
         FormatStyle(6)  =   "frmACCS505.frx":0450
         FormatStyle(7)  =   "frmACCS505.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS505.frx":0550
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   465
         Left            =   90
         TabIndex        =   15
         Top             =   6030
         Width           =   11505
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9480
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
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
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BackColor       =   14737632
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
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            Alignment       =   2
            BackColor       =   14737632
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
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   120
            Width           =   1935
            _ExtentX        =   3413
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin VB.Label lblCreateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   23
            Top             =   120
            Width           =   435
         End
         Begin VB.Label lblCreateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2760
            TabIndex        =   22
            Top             =   120
            Width           =   645
         End
         Begin VB.Label lblUpdateDate 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8520
            TabIndex        =   21
            Top             =   120
            Width           =   885
         End
         Begin VB.Label lblUpdateUser 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5640
            TabIndex        =   20
            Top             =   120
            Width           =   675
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000014&
         Height          =   2115
         Left            =   270
         TabIndex        =   12
         Top             =   3885
         Width           =   11175
         Begin EMS.SmartTextBox txtEngNickName 
            Height          =   315
            Left            =   9300
            TabIndex        =   8
            Top             =   1020
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtEngName 
            Height          =   315
            Left            =   2100
            TabIndex        =   7
            Top             =   1005
            Width           =   5895
            _ExtentX        =   10398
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
         Begin EMS.SmartTextBox txtThaiNickName 
            Height          =   315
            Left            =   9300
            TabIndex        =   6
            Top             =   615
            Width           =   1425
            _ExtentX        =   2514
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin VB.CheckBox ChkStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   255
            Left            =   2100
            TabIndex        =   10
            Top             =   1755
            Value           =   1  'Checked
            Width           =   855
         End
         Begin EMS.SmartTextBox txtThaiName 
            Height          =   315
            Left            =   2100
            TabIndex        =   5
            Top             =   615
            Width           =   5895
            _ExtentX        =   10398
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin EMS.SmartTextBox txtBankCode 
            Height          =   315
            Left            =   2100
            TabIndex        =   4
            Top             =   240
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   3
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
         Begin EMS.SmartTextBox txtBookBankNoMaxUnit 
            Height          =   315
            Left            =   2100
            TabIndex        =   9
            Top             =   1380
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   99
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
         Begin VB.Label lblBookBankNoMaxUnit 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "จำนวนหลักเลขที่บัญชีสูงสุด"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   150
            TabIndex        =   31
            Top             =   1410
            Width           =   1860
         End
         Begin VB.Label lblBankCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสธนาคาร"
            Height          =   195
            Left            =   1155
            TabIndex        =   30
            Top             =   300
            Width           =   840
         End
         Begin VB.Label lblEngNickName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อย่อ (อังกฤษ)"
            Height          =   195
            Left            =   8175
            TabIndex        =   26
            Top             =   1080
            Width           =   1020
         End
         Begin VB.Label lblEngName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อธนาคาร (อังกฤษ)"
            Height          =   195
            Left            =   615
            TabIndex        =   25
            Top             =   1065
            Width           =   1380
         End
         Begin VB.Label lblThaiNickName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อย่อ (ไทย)"
            Height          =   195
            Left            =   8340
            TabIndex        =   24
            Top             =   675
            Width           =   855
         End
         Begin VB.Label lblThaiName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อธนาคาร (ไทย)"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   810
            TabIndex        =   14
            Top             =   675
            Width           =   1185
         End
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            Height          =   195
            Left            =   1530
            TabIndex        =   13
            Top             =   1785
            Width           =   465
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   3
      Top             =   6630
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   29
      Top             =   6630
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS505"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS505"
Private Const SCREEN_ID = "ACCS505"
Private Const TITLE_NAME = "ข้อมูลธนาคาร"

Private mLock As clsLockUI
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private iMode As Enum_ScrMode
Private CurrentRow As Long

Private Enum COL
   BANK_CODE = 0
   Bank_Name_Th
   Bank_abbr_Th
   Bank_Name_En
   Bank_Abbr_En
   Status
   Book_Bank_No_Max_Unit
   BANK_ID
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
   Next obj
   
   ChkStatus.value = False
   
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
   
   Dim i As Long
   
   If Trim$(txtThaiName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblThaiName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtThaiName.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Trim$(txtBookBankNoMaxUnit.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblBookBankNoMaxUnit.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtBookBankNoMaxUnit.Visible And txtBookBankNoMaxUnit.Enabled Then txtBookBankNoMaxUnit.SetFocus
      GoTo BEFORE_EXIT
   Else
      If (CDbl(Unformat_Money(txtBookBankNoMaxUnit.Text)) < 1 Or CDbl(Unformat_Money(txtBookBankNoMaxUnit.Text)) > 15) Then
         MsgBox "ข้อมูลไม่ถูกต้อง เนื่องจากจำนวนหลักเลขที่บัญชีธนาคารสูงสุดต้องมากกว่าศูนย์ หรือไม่มากกว่า 15 หลัก โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If txtBookBankNoMaxUnit.Visible And txtBookBankNoMaxUnit.Enabled Then txtBookBankNoMaxUnit.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   If iMode = edit Then
      i = grdData.row
   ElseIf iMode = Add Then
      i = 0
   End If
   
   If txtBankCode.Text <> "" Then
      If Not ChkDupGridData(mCArray, txtBankCode.Text, i, COL.BANK_CODE, lblBankCode.Caption) Then
         mLock.UnlockUI
         If txtBankCode.Visible And txtBankCode.Enabled Then txtBankCode.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not ChkDupGridData(mCArray, txtThaiName.Text, i, COL.Bank_Name_Th, lblThaiName.Caption) Then
      mLock.UnlockUI
      If txtThaiName.Visible And txtThaiName.Enabled Then txtThaiName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtThaiNickName.Text <> "" Then
      If Not ChkDupGridData(mCArray, txtThaiNickName.Text, i, COL.Bank_abbr_Th, lblThaiNickName.Caption) Then
         mLock.UnlockUI
         If txtThaiNickName.Visible And txtThaiNickName.Enabled Then txtThaiNickName.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If txtEngName.Text <> "" Then
      If Not ChkDupGridData(mCArray, txtEngName.Text, i, COL.Bank_Name_En, lblEngName.Caption) Then
         mLock.UnlockUI
         If txtEngName.Visible And txtEngName.Enabled Then txtEngName.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If txtEngNickName.Text <> "" Then
      If Not ChkDupGridData(mCArray, txtEngNickName.Text, i, COL.Bank_Abbr_En, lblEngNickName.Caption) Then
         mLock.UnlockUI
         If txtEngNickName.Visible And txtEngNickName.Enabled Then txtEngNickName.SetFocus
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

Private Sub SetFocusGrid(ByVal pCode As String)
On Error GoTo ErrHandle
   
   Dim i As Long
   For i = 1 To mCArray.ItemCount
      If pCode = mCArray.data(i, COL.Bank_Name_Th) Then
         grdData.row = i
         
         txtBankCode.Text = mCArray.data(i, COL.BANK_CODE)
         txtThaiName.Text = mCArray.data(i, COL.Bank_Name_Th)
         txtThaiNickName.Text = mCArray.data(i, COL.Bank_abbr_Th)
         txtEngName.Text = mCArray.data(i, COL.Bank_Name_En)
         txtEngNickName.Text = mCArray(i, COL.Bank_Abbr_En)
         
         If mCArray.data(i, COL.Status) = ACTIVE_NAME Then
            ChkStatus.value = 1
         Else
            ChkStatus.value = 0
         End If

         txtBookBankNoMaxUnit.Text = mCArray(i, COL.Book_Bank_No_Max_Unit)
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

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสธนาคาร", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อธนาคาร (ไทย)", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อย่อ (ไทย)", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อธนาคาร (อังกฤษ)", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อย่อ (อังกฤษ)", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 3, jgexAlignCenter)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 350)
   
   Call mCArray.Init(COL.count)
   
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   grdData.AllowEdit = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer

   Index = 0
   grdData.tabIndex = Index
   Index = Index + 1
   txtBankCode.tabIndex = Index
   Index = Index + 1
   txtThaiName.tabIndex = Index
   Index = Index + 1
   txtThaiNickName.tabIndex = Index
   Index = Index + 1
   txtEngName.tabIndex = Index
   Index = Index + 1
   txtEngNickName.tabIndex = Index
   Index = Index + 1
   txtBookBankNoMaxUnit.tabIndex = Index
   Index = Index + 1
   ChkStatus.tabIndex = Index
   cmdAdd.tabIndex = Index
   Index = Index + 1
   cmdEdit.tabIndex = Index
   Index = Index + 1
   cmdDelete.tabIndex = Index
   Index = Index + 1
   cmdSave.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim pdata(COL.count) As String
   Dim i As Long
   Dim pCode As String
   Dim cls As clsPipeData
   
   LoadData = False

   mCArray.Clear
   mCGridEX.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "A5_LstBank", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   
   RowCount = val(SASDGetValue(gSaSc, rcode, row_count))

   Set cls = New clsPipeData
   
   Call cls.Init(gSaSc, ColumnPipe, RowCount, COL.count, rcode)
   
   Call cls.SetValue(COL.BANK_ID, "BANK_ID")
   Call cls.SetValue(COL.BANK_CODE, "BANK_CODE")
   Call cls.SetValue(COL.Bank_Name_Th, "BANK_NAME_TH")
   Call cls.SetValue(COL.Bank_abbr_Th, "BANK_ABBR_TH")
   Call cls.SetValue(COL.Bank_Name_En, "BANK_NAME_EN")
   Call cls.SetValue(COL.Bank_Abbr_En, "BANK_ABBR_EN")
   Call cls.SetValue(COL.Status, "STATUS")
   Call cls.SetValue(COL.Book_Bank_No_Max_Unit, "BOOK_BANK_NO_MAX_UNIT")
   Call cls.SetValue(COL.Create_User, "CREATE_USER")
   Call cls.SetValue(COL.Create_Date, "CREATE_DATETIME")
   Call cls.SetValue(COL.Update_User, "UPDATE_USER")
   Call cls.SetValue(COL.Update_Date, "UPDATE_DATETIME")
      
   For i = 0 To RowCount - 1
      pdata(COL.BANK_ID) = cls.GetValue(COL.BANK_ID)
      pdata(COL.BANK_CODE) = cls.GetValue(COL.BANK_CODE)
      pdata(COL.Bank_Name_Th) = cls.GetValue(COL.Bank_Name_Th)
      pdata(COL.Bank_abbr_Th) = cls.GetValue(COL.Bank_abbr_Th)
      pdata(COL.Bank_Name_En) = cls.GetValue(COL.Bank_Name_En)
      pdata(COL.Bank_Abbr_En) = cls.GetValue(COL.Bank_Abbr_En)
      
      pdata(COL.Status) = cls.GetValue(COL.Status)
      If pdata(COL.Status) = ACTIVE_CODE Then
         pdata(COL.Status) = ACTIVE_NAME
      Else
         pdata(COL.Status) = CANCEL_NAME
      End If

      pdata(COL.Book_Bank_No_Max_Unit) = cls.GetValue(COL.Book_Bank_No_Max_Unit)
      pdata(COL.Create_User) = cls.GetValue(COL.Create_User)
      pdata(COL.Create_Date) = modDate.ThaiDate(cls.GetValue(COL.Create_Date))
      pdata(COL.Update_User) = cls.GetValue(COL.Update_User)
      pdata(COL.Update_Date) = modDate.ThaiDate(cls.GetValue(COL.Update_Date))
      mCArray.Add pdata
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

Private Function SaveData(Optional setviceOption = "1") As Boolean
On Error GoTo ErrHandle
   Dim msg As String
   Dim pSASD As Long
   Dim rcode As Long
   Dim BankID As String
   Dim BankNameTh As String
   Dim BankAbbrTh As String
   Dim BankNameEn As String
   Dim BankAbbrEn As String
   Dim Status As String
   Dim BookBankNoMaxUnit As String
   Dim pMsgDetail  As String
   Dim pMsg As String
   Dim pCode As String
   Dim sOrg_ID As String

   SaveData = False
   
   BankNameTh = Trim$(txtThaiName.Text)
   BankAbbrTh = Trim$(txtThaiNickName.Text)
   BankNameEn = Trim$(txtEngName.Text)
   BankAbbrEn = Trim$(txtEngNickName.Text)
   BookBankNoMaxUnit = Trim$(txtBookBankNoMaxUnit.Text)
   sOrg_ID = gUser.ORG_ID
   
   If ChkStatus.value = 0 Then
      Status = CANCEL_CODE
   Else
      Status = ACTIVE_CODE
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_CODE", Trim$(txtBankCode.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_NAME_TH", BankNameTh) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_ABBR_TH", BankAbbrTh) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_NAME_EN", BankNameEn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_ABBR_EN", BankAbbrEn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", Status) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_NO_MAX_UNIT", BookBankNoMaxUnit) Then GoTo BEFORE_EXIT

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A5_InsBank", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      BankID = mCArray.data(grdData.RowIndex(grdData.row), COL.BANK_ID)
      If Not SASDAddVar(gSaSc, pSASD, "BANK_ID", BankID) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", setviceOption) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A5_UpdBank", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If gSaSc.SASDGetValue(rcode, "SERVICE_OPTION") = "2" Then
         msg = gSaSc.SASDGetValue(rcode, "RET_MSG_TH")
         If MsgBox(msg, vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
         Call CallSASDFree(gSaSc, pSASD, rcode)
         SaveData = SaveData("2")
         GoTo BEFORE_EXIT
      End If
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
   Dim sOrg_ID As String

   DeleteData = False
   Code = Trim$(mCArray.data(grdData.RowIndex(grdData.row), COL.BANK_ID))
   sOrg_ID = gUser.ORG_ID

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BANK_ID", Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrg_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A5_DelBank", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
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
   Call mLock.Init(Me)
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
   Call SetTabIndex
   Call initGrid

   If Not LoadData Then
      iMode = Initial
   Else
      iMode = Ready
   End If
   
   Call SetControl(False)
   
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

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS505 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
      
         txtBankCode.Text = mCArray(grdData.row, COL.BANK_CODE)
         txtThaiName.Text = mCArray(grdData.row, COL.Bank_Name_Th)
         txtThaiNickName.Text = mCArray(grdData.row, COL.Bank_abbr_Th)
         txtEngName.Text = mCArray(grdData.row, COL.Bank_Name_En)
         txtEngNickName.Text = mCArray(grdData.row, COL.Bank_Abbr_En)

         If mCArray(grdData.row, COL.Status) = ACTIVE_NAME Then
            ChkStatus.value = 1
         Else
            ChkStatus.value = 0
         End If

         txtBookBankNoMaxUnit.Text = mCArray(grdData.row, COL.Book_Bank_No_Max_Unit)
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

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim Code As String
   Code = mCArray(grdData.row, COL.Bank_Name_Th)
   
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   
   Call SetMode(Me, iMode)
   Call ClearField
   Call SetControl(False)
   Call SetFocusGrid(Code)
      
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
   If txtBankCode.Visible And txtBankCode.Enabled Then
      txtBankCode.SetFocus
   End If
   ChkStatus.value = 1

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   
   Call SetControl(True)
   Call SetMode(Me, iMode)
   
   mLock.UnlockUI
   If txtBankCode.Visible And txtBankCode.Enabled Then
      txtBankCode.SetFocus
   End If

BEFORE_EXIT:
    If Not mLock Is Nothing Then mLock.UnlockUI
    Exit Sub
ErrHandle:
    If Not mLock Is Nothing Then mLock.UnlockUI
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
   
   Dim Code As String
   Code = Trim$(txtThaiName.Text)

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   
   Call SetFocusGrid(Code)
   Call SetControl(False)
   Call SetMode(Me, iMode)
   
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
   
   Dim sRow As String
   sRow = grdData.row
   
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
   If Not grdData.RowCount > 0 Then
      Call ClearField
      iMode = Initial
      mLock.UnlockUI
   Else
      grdData.row = sRow
      Call grdData_RowColChange(grdData.row, 1)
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

