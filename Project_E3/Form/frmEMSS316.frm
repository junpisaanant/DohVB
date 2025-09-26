VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS316 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   $"frmEMSS316.frx":0000
   ClientHeight    =   7080
   ClientLeft      =   1710
   ClientTop       =   1845
   ClientWidth     =   11655
   LinkTopic       =   "Form2"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7080
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   3540
      TabIndex        =   19
      Top             =   6690
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1725
      Left            =   120
      TabIndex        =   1
      Top             =   4440
      Width           =   11445
      Begin VB.ComboBox cboGroup 
         Height          =   315
         Left            =   2790
         Style           =   2  'Dropdown List
         TabIndex        =   35
         Top             =   180
         Width           =   1815
      End
      Begin VB.ComboBox cboStatus 
         Height          =   315
         Left            =   5790
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   960
         Width           =   2025
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   300
         Left            =   1140
         TabIndex        =   7
         Top             =   1350
         Width           =   10095
         _ExtentX        =   17806
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
         MultiLine       =   -1  'True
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
      Begin EMS.SmartTextBox txtMachineType 
         Height          =   315
         Left            =   1140
         TabIndex        =   3
         Top             =   570
         Width           =   2955
         _ExtentX        =   5212
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   80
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
      Begin EMS.SmartTextBox txtMachineBrand 
         Height          =   315
         Left            =   5790
         TabIndex        =   4
         Top             =   570
         Width           =   5445
         _ExtentX        =   9604
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtMachineRelease 
         Height          =   315
         Left            =   1140
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   960
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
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
      Begin EMS.SmartTextBox txtOrder 
         Height          =   315
         Left            =   1140
         TabIndex        =   2
         Top             =   180
         Width           =   795
         _ExtentX        =   1402
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         InputStyle      =   6
         MaxValue        =   999999
         MaxLength       =   7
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
      Begin VB.CommandButton cmdMachineID 
         Caption         =   "..."
         Height          =   300
         Left            =   2400
         TabIndex        =   6
         Top             =   960
         Width           =   300
      End
      Begin EMS.SmartTextBox txtApi 
         Height          =   315
         Left            =   5790
         TabIndex        =   33
         Top             =   180
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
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
      Begin EMS.SmartTextBox txtSae 
         Height          =   315
         Left            =   9210
         TabIndex        =   34
         Top             =   180
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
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
      Begin VB.Label lblSae 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ความหนืด"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   8460
         TabIndex        =   32
         Top             =   240
         Width           =   705
      End
      Begin VB.Label lblApi 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชนิด/มาตรฐาน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4680
         TabIndex        =   31
         Top             =   240
         Width           =   1065
      End
      Begin VB.Label lblGroup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "กลุ่มน้ำมัน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   2040
         TabIndex        =   30
         Top             =   240
         Width           =   720
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   5280
         TabIndex        =   21
         Top             =   1020
         Width           =   465
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ลำดับที่"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   615
         TabIndex        =   18
         Top             =   240
         Width           =   480
      End
      Begin VB.Label lblMachineType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสชนิดน้ำมัน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   60
         TabIndex        =   17
         Top             =   630
         Width           =   1035
      End
      Begin VB.Label lblMachineBrand 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อชนิดน้ำมัน"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4800
         TabIndex        =   16
         Top             =   630
         Width           =   945
      End
      Begin VB.Label lblMachineRelease 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยนับ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   450
         TabIndex        =   15
         Top             =   1020
         Width           =   645
      End
      Begin VB.Label lblNote 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         Height          =   195
         Left            =   420
         TabIndex        =   14
         Top             =   1410
         Width           =   675
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   300
      Left            =   10440
      TabIndex        =   12
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   300
      Left            =   9300
      TabIndex        =   11
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   300
      Left            =   2400
      TabIndex        =   10
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   300
      Left            =   1260
      TabIndex        =   9
      Top             =   6690
      Width           =   1100
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   300
      Left            =   120
      TabIndex        =   8
      Top             =   6690
      Width           =   1100
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4275
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11445
      _ExtentX        =   20188
      _ExtentY        =   7541
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   11
      Column(1)       =   "frmEMSS316.frx":0005
      Column(2)       =   "frmEMSS316.frx":0129
      Column(3)       =   "frmEMSS316.frx":022D
      Column(4)       =   "frmEMSS316.frx":0331
      Column(5)       =   "frmEMSS316.frx":0431
      Column(6)       =   "frmEMSS316.frx":0535
      Column(7)       =   "frmEMSS316.frx":0635
      Column(8)       =   "frmEMSS316.frx":0735
      Column(9)       =   "frmEMSS316.frx":0835
      Column(10)      =   "frmEMSS316.frx":0939
      Column(11)      =   "frmEMSS316.frx":0A3D
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS316.frx":0B49
      FormatStyle(2)  =   "frmEMSS316.frx":0CA5
      FormatStyle(3)  =   "frmEMSS316.frx":0D55
      FormatStyle(4)  =   "frmEMSS316.frx":0E09
      FormatStyle(5)  =   "frmEMSS316.frx":0EE1
      FormatStyle(6)  =   "frmEMSS316.frx":0F99
      ImageCount      =   0
      PrinterProperties=   "frmEMSS316.frx":1079
   End
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   13
      Top             =   6690
      Width           =   1100
   End
   Begin EMS.SmartTextBox txtUpdateDate 
      Height          =   315
      Left            =   9720
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   6270
      Width           =   1755
      _ExtentX        =   3096
      _ExtentY        =   556
      Alignment       =   2
      BorderWidth     =   0
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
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
   Begin EMS.SmartTextBox txtUpdater 
      Height          =   315
      Left            =   6540
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   6270
      Width           =   1770
      _ExtentX        =   3122
      _ExtentY        =   556
      BorderWidth     =   0
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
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
      Left            =   3630
      TabIndex        =   24
      TabStop         =   0   'False
      Top             =   6270
      Width           =   1755
      _ExtentX        =   3096
      _ExtentY        =   556
      Alignment       =   2
      BorderWidth     =   0
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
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
   Begin EMS.SmartTextBox txtCreater 
      Height          =   315
      Left            =   750
      TabIndex        =   25
      TabStop         =   0   'False
      Top             =   6270
      Width           =   1770
      _ExtentX        =   3122
      _ExtentY        =   556
      BorderWidth     =   0
      BorderStyle     =   0
      BorderColor     =   0
      DisableBackColor=   14936298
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
   Begin VB.Label lblCreater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้สร้าง"
      Height          =   195
      Left            =   150
      TabIndex        =   29
      Top             =   6330
      Width           =   495
   End
   Begin VB.Label lblCreateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่สร้าง"
      Height          =   195
      Left            =   2790
      TabIndex        =   28
      Top             =   6330
      Width           =   735
   End
   Begin VB.Label lblUpdateDate 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "วันที่ปรับปรุง"
      Height          =   195
      Left            =   8640
      TabIndex        =   27
      Top             =   6330
      Width           =   975
   End
   Begin VB.Label lblUpdater 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ผู้ปรับปรุง"
      Height          =   195
      Left            =   5700
      TabIndex        =   26
      Top             =   6330
      Width           =   735
   End
End
Attribute VB_Name = "frmEMSS316"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 16
Private Const CONST_PTG_ORDER = 0
Private Const CONST_PTG_GROUP = 1
Private Const CONST_PTG_CODE = 2
Private Const CONST_PTG_DESC = 3
Private Const CONST_UNIT_SNAME = 4
Private Const CONST_STATUS = 5
Private Const CONST_REMARK = 6
Private Const CONST_CREATE_USER = 7
Private Const CONST_CREATE_DATE = 8
Private Const CONST_UPDATE_USER = 9
Private Const CONST_UPDATE_DATE = 10
Private Const CONST_API_CODE = 11
Private Const CONST_SAE_CODE = 12


Private Const CONST_PTG_ID = 13
Private Const CONST_UNIT_ID = 14
Private Const CONST_STATUS_ID = 15

Private mCArray As CGrdArray
Private mCArrayCbo As CGrdArray
Private mCGridEx As CGridEX

Private mUnitCode As String

Private mMode As Enum_ScrMode
Private mRecordCount As Long

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS316"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "กำหนดชนิดน้ำมัน"
Private Enum COL_CBO
   C_PETROL_GROUP_ID = 0
   C_GROUP_NAME
   C_GROUP_SHORT_NAME
   C_COUNT
End Enum


Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   mMode = Add
   Call SetMode(Me, mMode)
   Call SetLocalMode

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

   If mRecordCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   Call FillData
   
   Me.Enabled = True
   If grdData.Enabled Then
      grdData.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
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

   Dim lngRow As Long

   If MsgBox(GetMsg(Delete_Data_Confirm, "ชนิดน้ำมัน"), vbQuestion + vbYesNo + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If

   lngRow = grdData.RowIndex(grdData.row)

   If Not DeletePetrolGrade Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListPetrolGrade Then
      GoTo BEFORE_EXIT
   End If
   
   If mRecordCount > 0 Then
      mMode = Ready
      grdData.row = lngRow
   Else
      mMode = Initial
   End If
   
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   If cmdDelete.Enabled And cmdDelete.Visible Then
      cmdDelete.SetFocus
   End If
   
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

   mMode = Edit
   Call SetMode(Me, mMode)
   Call SetLocalMode

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
   frmMainMenu.show
   Unload Me
End Sub

Private Sub cmdMachineID_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim strID As String
   Dim strName As String

   frmEMSS633.show vbModal
   strID = frmEMSS633.UnitID
   strName = frmEMSS633.UnitName
   Unload frmEMSS633
   If Len(strID) > 0 And Len(strName) > 0 Then
      mUnitCode = strID
      txtMachineRelease.Text = strName
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function DeletePetrolGrade() As Boolean
On Error GoTo ErrHandle

   Dim strServiceName As String
   Dim strRetMsg As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strID As String

   DeletePetrolGrade = False
   
   strServiceName = "E3_DelPetrolGrade"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strID = mCArray.data(grdData.RowIndex(grdData.row), CONST_PTG_ID)
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   DeletePetrolGrade = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeletePetrolGrade")
   err.Raise gErrhandler.LastErrNo, "DeletePetrolGrade", gErrhandler.LastErrMsg
End Function

Private Function PrintReport(Errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim clsReport As clsReport

   PrintReport = False

   Set clsReport = New clsRptEMSF316
   Load frmPreview
   Set clsReport.VSPrinter = frmPreview.mSVSP
     
      
   If Not clsReport.Prints(Errcode) Then GoTo BEFORE_EXIT
   
   PrintReport = True
   
BEFORE_EXIT:
   Set clsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Errcode As Long

   If Not PrintReport(Errcode) Then GoTo BEFORE_EXIT

   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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

   Dim strID As String

   If Not VAlidateData Then
         GoTo BEFORE_EXIT
      End If

   If mMode = Add Then
      If Not InsertPetrolGrade Then
         GoTo BEFORE_EXIT
      End If
      strID = Trim$(txtOrder.Text)
   ElseIf mMode = Edit Then
      If Not UpdatePetrolGrade Then
         GoTo BEFORE_EXIT
      End If
      strID = mCArray.data(grdData.RowIndex(grdData.row), CONST_PTG_ID)
   End If
   
   If Not ListPetrolGrade Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetFocusGrid(mMode, strID)
   
   If mRecordCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If
   
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   Call FillData
   
   Me.Enabled = True
   If grdData.Enabled Then
      grdData.SetFocus
   End If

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

Private Function InsertPetrolGrade() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strStatus As String
   Dim sPETROL_GROUP_ID As String

   InsertPetrolGrade = False
   
   strServiceName = "E3_InsPetrolGrade"
   sPETROL_GROUP_ID = mCArrayCbo(cboGroup.listindex + 1, COL_CBO.C_PETROL_GROUP_ID)
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_ORDER", Trim$(UnFormat_Number(txtOrder.Text, 0))) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "UNIT_ID", mUnitCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_CODE", Trim$(txtMachineType.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_DESC", Trim$(txtMachineBrand.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GROUP_ID", sPETROL_GROUP_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "API_CODE", Trim$(txtApi.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SAE_CODE", Trim$(txtSae.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If cboStatus.listindex = 0 Then
      strStatus = "Y"
   ElseIf cboStatus.listindex = 1 Then
      strStatus = "P"
   Else
      strStatus = "N"
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "STATUS", strStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout, , , True, True) Then
      GoTo BEFORE_EXIT
   End If

   InsertPetrolGrade = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertPetrolGrade")
   err.Raise gErrhandler.LastErrNo, "InsertPetrolGrade", gErrhandler.LastErrMsg
End Function

Private Function VAlidateData() As Boolean
On Error GoTo ErrHandle

   VAlidateData = False
   
   If Len(Trim$(txtOrder.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtOrder.Enabled Then
         txtOrder.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If val(txtOrder.Text) <= 0 Then
      MsgBox GetMsg(Invalid_Data, "ลำดับที่"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtOrder.Enabled Then
         txtOrder.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtMachineType.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "รหัสชนิดน้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMachineType.Enabled Then
         txtMachineType.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtMachineBrand.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชื่อชนิดน้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtMachineBrand.Enabled Then
         txtMachineBrand.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtMachineRelease.Text)) = 0 Or val(mUnitCode) = 0 Then
      MsgBox GetMsg(Missing_Data, "หน่วยนับ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cmdMachineID.Enabled Then
         cmdMachineID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboGroup.listindex < 0 Then
      MsgBox GetMsg(Missing_Data, "กลุ่มน้ำมัน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If cboGroup.Enabled Then
         cboGroup.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtApi.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, lblApi.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtApi.Enabled Then
         txtApi.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtSae.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, lblSae.Caption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtSae.Enabled Then
         txtSae.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   VAlidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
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
   
   mScreenNo = SCREENNO(MODULE_NAME) & "-C"
   Me.tag = mScreenNo
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdPrint.tag = "PRINT"
   
   Call InitForm_Style(Me)
   Call InitGrid
   Call InitData
   
   mMode = Initial
   Call SetMode(Me, mMode)
   Call SetLocalMode
   Call ListCombo
   
   If Not ListPetrolGrade Then
      GoTo BEFORE_EXIT
   End If
   
   If mRecordCount > 0 Then
      mMode = Ready
      Call SetMode(Me, mMode)
      Call SetLocalMode
   End If
   
   Call FillData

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

Private Function ListPetrolGrade() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   
   Dim cls As clsPipeData

   ListPetrolGrade = False
   
   strServiceName = "E3_LstPetrolGrade"
   strServiceOption = "1"
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", strServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   Set cls = New clsPipeData
   
   With cls
      
      If Not .init(gSASc, ColumnPipe, mRecordCount, CONST_COL_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(CONST_PTG_ORDER, "PETROL_GRADE_ORDER")
      Call .SetValue(CONST_PTG_GROUP, "GROUP_SHORT_NAME")
      Call .SetValue(CONST_PTG_CODE, "PETROL_GRADE_CODE")
      Call .SetValue(CONST_PTG_DESC, "PETROL_GRADE_DESC")
      Call .SetValue(CONST_UNIT_SNAME, "UNIT_SHORT_NAME")
      Call .SetValue(CONST_REMARK, "REMARK")
      Call .SetValue(CONST_CREATE_USER, "CREATE_USER")
      Call .SetValue(CONST_CREATE_DATE, "CREATE_DATETIME")
      Call .SetValue(CONST_UPDATE_USER, "UPDATE_USER")
      Call .SetValue(CONST_UPDATE_DATE, "UPDATE_DATETIME")
      Call .SetValue(CONST_PTG_ID, "PETROL_GRADE_ID")
      Call .SetValue(CONST_UNIT_ID, "UNIT_ID")
      Call .SetValue(CONST_STATUS_ID, "STATUS")
      Call .SetValue(CONST_API_CODE, "API_CODE")
      Call .SetValue(CONST_SAE_CODE, "SAE_CODE")
   
      For i = 1 To mRecordCount
         
         pData(CONST_PTG_ORDER) = .GetValue(CONST_PTG_ORDER)
         pData(CONST_PTG_GROUP) = .GetValue(CONST_PTG_GROUP)
         pData(CONST_PTG_CODE) = .GetValue(CONST_PTG_CODE)
         pData(CONST_PTG_DESC) = .GetValue(CONST_PTG_DESC)
         pData(CONST_UNIT_SNAME) = .GetValue(CONST_UNIT_SNAME)
         pData(CONST_REMARK) = .GetValue(CONST_REMARK)
         pData(CONST_CREATE_USER) = .GetValue(CONST_CREATE_USER)
         pData(CONST_CREATE_DATE) = UserDateToThai(.GetValue(CONST_CREATE_DATE))
         pData(CONST_UPDATE_USER) = .GetValue(CONST_UPDATE_USER)
         pData(CONST_UPDATE_DATE) = UserDateToThai(.GetValue(CONST_UPDATE_DATE))
         
         pData(CONST_PTG_ID) = .GetValue(CONST_PTG_ID)
         pData(CONST_UNIT_ID) = .GetValue(CONST_UNIT_ID)
         pData(CONST_STATUS_ID) = .GetValue(CONST_STATUS_ID)
         
         If pData(CONST_STATUS_ID) = "Y" Then
            pData(CONST_STATUS) = gOK
         ElseIf pData(CONST_STATUS_ID) = "N" Then
            pData(CONST_STATUS) = gCancel
         ElseIf pData(CONST_STATUS_ID) = "P" Then
            pData(CONST_STATUS) = "ไม่สามารถรับเพิ่ม"
         End If
         
         pData(CONST_API_CODE) = .GetValue(CONST_API_CODE)
         pData(CONST_SAE_CODE) = .GetValue(CONST_SAE_CODE)
         
         If Not mCArray.Add(pData) Then
            GoTo BEFORE_EXIT
         End If

      Next i
   
   End With
   
   mCGridEx.Rebind
   
   ListPetrolGrade = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListPetrolGrade")
   err.Raise gErrhandler.LastErrNo, "ListPetrolGrade", gErrhandler.LastErrMsg
End Function

Private Function ListCombo() As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData(COL_CBO.C_COUNT) As String
   
   Dim cls As clsPipeData
   
   Set mCArrayCbo = New CGrdArray
   
   Call mCArrayCbo.init(COL_CBO.C_COUNT)

   ListCombo = False
   
   strServiceName = "E3_LstPetrolGroup"
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   mRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   Set cls = New clsPipeData
   
   With cls
   
   cboGroup.Clear
      
      If Not .init(gSASc, ColumnPipe, mRecordCount, COL_CBO.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(COL_CBO.C_PETROL_GROUP_ID, "PETROL_GROUP_ID")
      Call .SetValue(COL_CBO.C_GROUP_SHORT_NAME, "GROUP_SHORT_NAME")
      Call .SetValue(COL_CBO.C_GROUP_NAME, "GROUP_NAME")
   
      For i = 1 To mRecordCount
         
         pData(COL_CBO.C_PETROL_GROUP_ID) = .GetValue(COL_CBO.C_PETROL_GROUP_ID)
         pData(COL_CBO.C_GROUP_SHORT_NAME) = .GetValue(COL_CBO.C_GROUP_SHORT_NAME)
         pData(COL_CBO.C_GROUP_NAME) = .GetValue(COL_CBO.C_GROUP_NAME)
         
         cboGroup.AddItem pData(COL_CBO.C_GROUP_SHORT_NAME)
         mCArrayCbo.Add pData
      Next i
   
   End With
      
   ListCombo = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListCombo")
   err.Raise gErrhandler.LastErrNo, "ListCombo", gErrhandler.LastErrMsg
End Function

Private Function UpdatePetrolGrade() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim strStatus As String
   Dim strID As String
   Dim sPETROL_GROUP_ID As String

   UpdatePetrolGrade = False
   
   strServiceName = "E3_UpdPetrolGrade"
   sPETROL_GROUP_ID = mCArrayCbo(cboGroup.listindex + 1, COL_CBO.C_PETROL_GROUP_ID)
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strID = mCArray.data(grdData.RowIndex(grdData.row), CONST_PTG_ID)
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_ORDER", Trim$(UnFormat_Number(txtOrder.Text, 0))) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "UNIT_ID", mUnitCode) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_CODE", Trim$(txtMachineType.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GRADE_DESC", Trim$(txtMachineBrand.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "PETROL_GROUP_ID", sPETROL_GROUP_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "API_CODE", Trim$(txtApi.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SAE_CODE", Trim$(txtSae.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If cboStatus.listindex = 0 Then
      strStatus = "Y"
   ElseIf cboStatus.listindex = 1 Then
      strStatus = "P"
   Else
      strStatus = "N"
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "STATUS", strStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout, , , True, True) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdatePetrolGrade = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdatePetrolGrade")
   err.Raise gErrhandler.LastErrNo, "UpdatePetrolGrade", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มน้ำมัน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสชนิดน้ำมัน", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อชนิดน้ำมัน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้/ยกเลิก", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส API", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส SAE", 2, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "PTG_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "UNIT_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Y/N", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 13

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.ColumnFormat(CONST_PTG_ORDER + 1) = cfNumber
   mCGridEx.ColumnFormat(CONST_PTG_CODE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_PTG_DESC + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_UNIT_SNAME + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_STATUS + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_REMARK + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_CREATE_USER + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_CREATE_DATE + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_UPDATE_USER + 1) = cfNone
   mCGridEx.ColumnFormat(CONST_UPDATE_DATE + 1) = cfNone
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS316 = Nothing
   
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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call FillData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillData()
On Error GoTo ErrHandle

   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   mUnitCode = mCArray.data(grdData.RowIndex(grdData.row), CONST_UNIT_ID)
   txtOrder.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_PTG_ORDER)
   cboGroup.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_PTG_GROUP)
   txtMachineType.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_PTG_CODE)
   txtMachineBrand.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_PTG_DESC)
   txtMachineRelease.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_UNIT_SNAME)
   
   txtRemark.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_REMARK)
   If mCArray.data(grdData.RowIndex(grdData.row), CONST_STATUS_ID) = "Y" Then
      cboStatus.listindex = 0
   ElseIf mCArray.data(grdData.RowIndex(grdData.row), CONST_STATUS_ID) = "P" Then
      cboStatus.listindex = 1
   Else
      cboStatus.listindex = 2
   End If
   
   txtCreateDate.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_CREATE_DATE)
   txtCreater.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_CREATE_USER)
   txtUpdateDate.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_UPDATE_DATE)
   txtUpdater.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_UPDATE_USER)
   
   txtApi.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_API_CODE)
   txtSae.Text = mCArray.data(grdData.RowIndex(grdData.row), CONST_SAE_CODE)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle
   
   cboStatus.Clear
   cboStatus.AddItem "ใช้"
   cboStatus.AddItem "ไม่สามารถรับเพิ่ม"
   cboStatus.AddItem "ยกเลิก"
   cboStatus.listindex = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle
   
   If mMode = Initial Then
      txtMachineBrand.Locked = True
      txtMachineType.Locked = True
      txtOrder.Locked = True
      txtRemark.Locked = True
      txtApi.Locked = True
      txtSae.Locked = True
      
      cboStatus.Enabled = False
      cmdMachineID.Enabled = False
      cboGroup.Enabled = False
      
      mUnitCode = ""
      txtMachineBrand.Text = ""
      txtMachineType.Text = ""
      txtMachineRelease.Text = ""
      txtOrder.Text = ""
      txtRemark.Text = ""
      cboStatus.listindex = 0
      cboGroup.listindex = -1
      txtApi.Text = ""
      txtSae.Text = ""
      
      txtCreateDate.Text = ""
      txtCreater.Text = ""
      txtUpdateDate.Text = ""
      txtUpdater.Text = ""
      
   ElseIf mMode = Ready Then
      txtMachineBrand.Locked = True
      txtMachineType.Locked = True
      txtOrder.Locked = True
      txtRemark.Locked = True
      txtApi.Locked = True
      txtSae.Locked = True
      
      cboStatus.Enabled = False
      cmdMachineID.Enabled = False
      cboGroup.Enabled = False
      
   ElseIf mMode = Add Then
      txtMachineBrand.Locked = False
      txtMachineType.Locked = False
      txtOrder.Locked = False
      txtRemark.Locked = False
      txtApi.Locked = False
      txtSae.Locked = False
      
      cboStatus.Enabled = True
      cmdMachineID.Enabled = True
      cboGroup.Enabled = True
      
      mUnitCode = ""
      txtMachineBrand.Text = ""
      txtMachineType.Text = ""
      txtMachineRelease.Text = ""
      txtOrder.Text = ""
      txtRemark.Text = ""
      txtApi.Text = ""
      txtSae.Text = ""
      cboStatus.listindex = 0
      cboGroup.listindex = -1
      
      txtCreateDate.Text = ""
      txtCreater.Text = ""
      txtUpdateDate.Text = ""
      txtUpdater.Text = ""
      
      txtOrder.SetFocus
   
   ElseIf mMode = Edit Then
      txtMachineBrand.Locked = False
      txtMachineType.Locked = False
      txtOrder.Locked = False
      txtRemark.Locked = False
      txtApi.Locked = False
      txtSae.Locked = False
      
      cboStatus.Enabled = True
      cmdMachineID.Enabled = True
      cboGroup.Enabled = True
      
      'txtUpdateDate.Text = ""
      'txtUpdater.Text = ""
      
      txtOrder.SetFocus
      
   End If
   
   txtMachineBrand.TabStop = Not txtMachineBrand.Locked
   txtMachineType.TabStop = Not txtMachineType.Locked
   txtOrder.TabStop = Not txtOrder.Locked
   txtRemark.TabStop = Not txtRemark.Locked
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusGrid(pLastMode As Enum_ScrMode, pID As String)
On Error GoTo ErrHandle

   Dim lngResult As Long

   If pLastMode = Add Then
      lngResult = mCArray.FindItem(CONST_PTG_ORDER, pID)
   ElseIf pLastMode = Edit Then
      lngResult = mCArray.FindItem(CONST_PTG_ID, pID)
   End If
   
   If lngResult > 0 Then
      grdData.row = lngResult
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid")
   err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub txtMachineBrand_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtMachineBrand)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMachineBrand_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMachineRelease_Click()
   Call SetHighLightTextBox(txtMachineRelease)
End Sub

Private Sub txtMachineType_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtMachineType)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMachineType_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOrder_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtOrder)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrder_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRemark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
