VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS181 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7305
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11970
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7305
   ScaleWidth      =   11970
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9030
      TabIndex        =   35
      Top             =   6740
      Width           =   1275
   End
   Begin VB.CommandButton cmdAccountDetail 
      Caption         =   "รายละเอียดบัญชีย่อย"
      Height          =   375
      Left            =   5430
      TabIndex        =   31
      Top             =   6740
      Width           =   1695
   End
   Begin VB.CommandButton cmdCopy 
      Caption         =   "คัดลอก"
      Height          =   375
      Left            =   4080
      TabIndex        =   30
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   27
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   30
      TabIndex        =   26
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2730
      TabIndex        =   25
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   1
      Top             =   -90
      Width           =   11715
      Begin VB.ComboBox cboBudgetYear 
         Height          =   315
         Left            =   1170
         TabIndex        =   23
         Top             =   270
         Width           =   1215
      End
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   435
         Left            =   120
         TabIndex        =   2
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
            Left            =   3510
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9630
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   10
            Top             =   60
            Width           =   555
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   9
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   8
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   7
            Top             =   60
            Width           =   735
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มบัญชีย่อย"
         Height          =   5565
         Left            =   90
         TabIndex        =   11
         Top             =   660
         Width           =   11535
         Begin VB.CommandButton cmdAddList 
            Caption         =   "เพิ่มรายการ"
            Height          =   375
            Left            =   10080
            TabIndex        =   18
            Top             =   4080
            Width           =   1365
         End
         Begin VB.CommandButton cmdCancellist 
            Caption         =   "ยกเลิกรายการ"
            Height          =   375
            Left            =   10080
            TabIndex        =   33
            Top             =   5010
            Width           =   1365
         End
         Begin VB.OptionButton optGroupType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "เป้าหมายการดำเนินงาน (วันมาตรฐาน)"
            Height          =   375
            Index           =   3
            Left            =   5670
            TabIndex        =   29
            Top             =   4080
            Width           =   3165
         End
         Begin VB.OptionButton optGroupType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าใช้จ่ายค้างจ่ายปีก่อน"
            Height          =   375
            Index           =   1
            Left            =   2250
            TabIndex        =   28
            Top             =   4080
            Width           =   1935
         End
         Begin VB.OptionButton optGroupType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายได้"
            Height          =   375
            Index           =   0
            Left            =   1170
            TabIndex        =   21
            Top             =   4080
            Width           =   855
         End
         Begin VB.ComboBox cboBudgetType 
            Height          =   315
            ItemData        =   "frmACCS181.frx":0000
            Left            =   1170
            List            =   "frmACCS181.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   20
            Top             =   4590
            Width           =   1605
         End
         Begin VB.CommandButton cmdDeleteList 
            Caption         =   "ลบรายการ"
            Height          =   375
            Left            =   10080
            TabIndex        =   19
            Top             =   5010
            Width           =   1365
         End
         Begin VB.OptionButton optGroupType 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ค่าใช้จ่าย"
            Height          =   375
            Index           =   2
            Left            =   4440
            MaskColor       =   &H00000000&
            TabIndex        =   14
            Top             =   4080
            Width           =   1095
         End
         Begin GridEX20.GridEX grdData 
            Height          =   3675
            Left            =   90
            TabIndex        =   12
            Top             =   240
            Width           =   11250
            _ExtentX        =   19844
            _ExtentY        =   6482
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            HeaderStyle     =   3
            MethodHoldFields=   -1  'True
            AllowEdit       =   0   'False
            BorderStyle     =   3
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmACCS181.frx":0004
            FormatStyle(2)  =   "frmACCS181.frx":0160
            FormatStyle(3)  =   "frmACCS181.frx":0210
            FormatStyle(4)  =   "frmACCS181.frx":02C4
            FormatStyle(5)  =   "frmACCS181.frx":039C
            FormatStyle(6)  =   "frmACCS181.frx":0454
            FormatStyle(7)  =   "frmACCS181.frx":0534
            ImageCount      =   0
            PrinterProperties=   "frmACCS181.frx":0554
         End
         Begin EMS.SmartTextBox txtAccDetail 
            Height          =   315
            Left            =   1170
            TabIndex        =   22
            Top             =   5040
            Width           =   7665
            _ExtentX        =   13520
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   12632256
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
         Begin VB.CommandButton cmdEditList 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   10080
            TabIndex        =   17
            Top             =   4530
            Width           =   1365
         End
         Begin VB.CommandButton cmdSaveList 
            Caption         =   "บันทึกรายการ"
            Height          =   375
            Left            =   10080
            TabIndex        =   34
            Top             =   4530
            Width           =   1365
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อบัญชีย่อย "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   180
            TabIndex        =   16
            Top             =   5085
            Width           =   885
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "กลุ่มบัญชี "
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   210
            TabIndex        =   15
            Top             =   4635
            Width           =   855
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภท "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   330
            TabIndex        =   13
            Top             =   4140
            Width           =   735
         End
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H000000FF&
         Height          =   255
         Left            =   30
         TabIndex        =   24
         Top             =   300
         Width           =   975
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10350
      TabIndex        =   0
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10350
      TabIndex        =   32
      Top             =   6740
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS181"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS181"
Private Const SCREEN_ID = "ACCS181"
Private Const TITLE_NAME = " ข้อมูลกลุ่มบัญชีสำหรับรายงาน"
Private CountAct As Long

Private Const A_GROUP_TYPE = "ค่าใช้จ่ายค้างจ่ายปีก่อน"
Private Const B_GROUP_TYPE = "เป้าหมายการดำเนินงาน"
Private Const E_GROUP_TYPE = "ค่าใช้จ่าย"
Private Const I_GROUP_TYPE = "รายได้"

Private Const a = 1
Private Const b = 3
Private Const E = 2
Private Const i = 0

Private Const R_BUDGET_TYPE = "รายได้ค่าเช่า"
Private Const X_BUDGET_TYPE = "รายได้อื่นๆ"

Private iMode As Enum_ScrMode
Private iModeList As Enum_ScrMode
Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private Enum COL
   GROUP_TYPE
   BUDGET_TYPE
   ACC_GROUP_NAME
   ACC_GROUP_ID
   BUDGET_YEAR
   CREATE_USER
   CREATE_DATETIME
   UPDATE_USER
   UPDATE_DATETIME
   ROW_COUNT_H
   count
End Enum

'GRID1
Private Const CONST_COL_COUNT = 3
Private Const CONST_1 = 0
Private Const CONST_2 = 1
Private Const CONST_3 = 2

Private out_1 As String
Private out_2 As String
Private out_3 As String

Private lng_1 As Long
Private lng_2 As Long
Private lng_3 As Long

Dim blnEOF As Boolean

'GRID2
Private Const CONST_COL_COUNT2 = 2
Private Const CONST_DETAIL = 0
Private Const CONST_AMOUNT = 1
Private out_DETAIL As String
Private out_AMOUNT As String
Private lng_DETAIL As Long
Private lng_AMOUNT As Long
Private mCGridEX2 As CGridEX
Private mCArray2 As CgrdArray
Dim blnEOF2 As Boolean
Dim sYear As String



Private Sub cmdAccountDetail_Click()
On Error GoTo ErrHandle

     If CheckAccount Then
          Dim frm As frmACCS181_1
     
          Set frm = New frmACCS181_1
          frm.P_ACC_GROUP_ID = mCArray(grdData.row, COL.ACC_GROUP_ID)
          frm.P_P_GROUP_TYPE = mCArray(grdData.row, COL.GROUP_TYPE)
          frm.P_P_BUDGET_TYPE = mCArray(grdData.row, COL.BUDGET_TYPE)
          frm.P_P_ACC_GROUP_NAME = mCArray(grdData.row, COL.ACC_GROUP_NAME)
          frm.P_BUDGET_YEAR = cboBudgetYear.text
          Load frm
          Call Openform_Child(frm, frmMain.hWnd, True)
     Else
          'แสดงข้อความกรณีที่ยังไม่ได้ทำ Mapping รหัสบัญชี ประจำปีนั้นๆ
          MsgBox GetMsg(No_Data_Found, "ผังบัญชีประจำปี " & cboBudgetYear.text & vbNewLine & "ต้องทำการจัดทำผังบัญชีประจำปี " & cboBudgetYear.text & " ก่อน"), vbExclamation, MSG_TITLE_EXCLAMATION
     End If

BEFORE_EXIT:

   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAccountDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   iMode = Add
   iModeList = Ready
   Call ClearField
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
'   txtCode.enabled = True
'   txtNickName.enabled = True
'   txtName.enabled = True
   
   If cboBudgetYear.ListCount > 0 Then
      cboBudgetYear.text = val(cboBudgetYear.List(0)) + 1
   End If
   
   optGroupType(i) = True
   
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)

   If cboBudgetType.Enabled Then cboBudgetType.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddList_Click()
On Error GoTo ErrHandle

   iModeList = Add
   
   Call ClearField
   cboBudgetType.Enabled = True
   optGroupType(a).Enabled = True
   optGroupType(b).Enabled = True
   optGroupType(E).Enabled = True
   optGroupType(i).Enabled = True
   txtAccDetail.Enabled = True

   
   Call SetListMode(iModeList)
   
   If cboBudgetType.Enabled Then cboBudgetType.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelList_Click()
On Error GoTo ErrHandle

   If grdData.Rowcount > 0 Then
      Call FocusGrid
      cmdEditList.Enabled = True
      cmdDeleteList.Enabled = True
      If grdData.Enabled Then grdData.SetFocus
   Else
      Call ClearField
      cmdEditList.Enabled = False
      cmdDeleteList.Enabled = False
      If cmdAddList.Enabled Then cmdAddList.SetFocus
   End If
   
   iModeList = Ready

   Call SetListMode(iModeList)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCopy_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   
   Dim sRow As String
   sRow = grdData.row
   
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   
   If MsgBox("ต้องการคัดลอกข้อมูล " & TITLE_NAME & _
             " ปีงบประมาณ " & cboBudgetYear.text & _
             " ใช่หรือไม่", _
            vbYesNo + vbQuestion + vbDefaultButton2, _
            MSG_TITLE_QUESTION) = vbNo _
            Then GoTo BEFORE_EXIT
            
   If Not CopyData Then GoTo BEFORE_EXIT
   
   Call ClearField
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   If Not LoadCboData Then
   GoTo BEFORE_EXIT
   End If
   
   
   cboBudgetYear.listindex = 0
   
   If Not LoadData Then
      iMode = Initial
      If Not mLock Is Nothing Then mLock.UnlockUI
      If cboBudgetYear.Enabled Then cboBudgetYear.SetFocus
   Else
      iMode = Ready
      If Not mLock Is Nothing Then mLock.UnlockUI
      If grdData.Enabled Then grdData.SetFocus
   End If

'   iMode = Initial
'   iModeList = Initial
'
'   Call SetLocalMode(iMode)
'   Call SetListMode(iModeList)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCopy_Click")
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
   
   Call ClearField
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   
   Call LoadCboData
   
   iMode = Initial
   iModeList = Initial
   
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   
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

Private Sub cmdDeleteList_Click()
On Error GoTo ErrHandle

   Dim sDetail As String
   sDetail = "รายละเอียดข้อมูลกลุ่มบัญชีสำหรับรายงาน " & cboBudgetYear.text
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   
   mCArray.Remove (grdData.row)
   mCGridEX.Rebind
   
   If grdData.Rowcount > 0 Then
      Call FocusGrid
      cmdEditList.Enabled = True
      cmdDeleteList.Enabled = True
   Else
      Call ClearField
      cmdEditList.Enabled = False
      cmdDeleteList.Enabled = False
      iModeList = Ready
      Call SetListMode(iModeList)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iMode = edit
   iModeList = Ready
      
   Call SetListMode(iModeList)
   Call FocusGrid
   Call SetLocalMode(iMode)
   
   If grdData.Enabled Then grdData.SetFocus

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
On Error GoTo ErrHandle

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Dim EmptyData As Boolean

   If Len(cboBudgetYear.text) <> 4 Then
      If Len(cboBudgetYear.text) = 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      ElseIf Len(cboBudgetYear.text) <> 4 Then
      Call GetResMsg(0, GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      mLock.UnlockUI
      If cboBudgetYear.Enabled Then cboBudgetYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If iMode = Add And grdData.Rowcount = 0 Then
      Call MsgBox("กรุณาระบุข้อมูลในกลุ่มบัญชีสำหรับรายงานอย่างน้อย 1 รายการ", vbOKOnly, "ข้อความเตือน")
      GoTo BEFORE_EXIT
   ElseIf iMode = edit And grdData.Rowcount = 0 Then
      EmptyData = True
   End If
      
   If Not SaveData Then
      GoTo BEFORE_EXIT
   End If
   
   sYear = cboBudgetYear.text
   
   If EmptyData Then
      If Not LoadCboData(False) Then
         cboBudgetYear.text = ""
      End If
      Call ClearField
      iMode = Initial
   Else
    Call LoadCboData
      cboBudgetYear.text = sYear
      Call LoadData
      
      iMode = Ready
   End If
   
   iModeList = Initial
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
         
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

Private Sub cmdSaveList_Click()
On Error GoTo ErrHandle

   Dim pData(COL.count) As String
   Dim str As String
   
   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

         If optGroupType(i) = True Then pData(COL.GROUP_TYPE) = I_GROUP_TYPE
         If optGroupType(a) = True Then pData(COL.GROUP_TYPE) = A_GROUP_TYPE
         If optGroupType(E) = True Then pData(COL.GROUP_TYPE) = E_GROUP_TYPE
         If optGroupType(b) = True Then pData(COL.GROUP_TYPE) = B_GROUP_TYPE

         If cboBudgetType.listindex = 0 And optGroupType(i) Then pData(COL.BUDGET_TYPE) = R_BUDGET_TYPE
         If cboBudgetType.listindex = 1 And optGroupType(i) Then pData(COL.BUDGET_TYPE) = X_BUDGET_TYPE
         If cboBudgetType.listindex = 0 And optGroupType(E) Then pData(COL.BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_P
         If cboBudgetType.listindex = 1 And optGroupType(E) Then pData(COL.BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_O
         If cboBudgetType.listindex = 2 And optGroupType(E) Then pData(COL.BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_I
         If cboBudgetType.listindex = 3 And optGroupType(E) Then pData(COL.BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_H
         If cboBudgetType.listindex = 4 And optGroupType(E) Then pData(COL.BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_E

        pData(COL.ACC_GROUP_NAME) = txtAccDetail.text

   
   str = txtAccDetail.text

   mCArray.Add pData
   mCGridEX.Rebind

   grdData.row = mCArray.FindPattern(COL.ACC_GROUP_NAME, str)

   Call ClearField
   
   If cboBudgetType.Enabled Then
      cboBudgetType.SetFocus
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSaveList_Click")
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

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer
Dim IDX As Integer

   Call SetCtrlProperty(cboBudgetYear, i)
   Call SetCtrlProperty(grdData, i)
   
   For IDX = optGroupType.LBound To optGroupType.UBound
      Call SetCtrlProperty(optGroupType(IDX), i)
   Next IDX
   
   Call SetCtrlProperty(cboBudgetType, i)
   Call SetSmartTextBoxProperty(txtAccDetail, i, , , gMaxLengthName)
   
   Call SetCtrlProperty(cmdAddList, i)
   Call SetCtrlProperty(cmdEditList, i)
   Call SetCtrlProperty(cmdDeleteList, i)
   Call SetCtrlProperty(cmdSaveList, i)
   Call SetCtrlProperty(cmdCancelList, i)
   
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdCopy, i)
   Call SetCtrlProperty(cmdAccountDetail, i)
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   
   Call SetCtrlProperty(cmdExit, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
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
   cmdAdd.tag = SERVICE_CODE_ADD
   cmdEdit.tag = SERVICE_CODE_EDIT
   cmdDelete.tag = SERVICE_CODE_DELETE
   cmdCopy.tag = "COPPY"

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call InitCtrlProperty
   
   iMode = Initial
   iModeList = Initial
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   
   optGroupType(i).value = True

   If Not LoadCboData Then
      GoTo BEFORE_EXIT
   End If
   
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

Private Sub DoExit()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มบัญชี", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มบัญชีย่อย", 9, jgexAlignLeft)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
'   mCGridEX.ColumnFormat(CONST_1 + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_2 + 1) = cfNone
'   mCGridEX.ColumnFormat(CONST_3 + 1) = cfNone
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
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
   Dim Rowcount As Long
   Dim pData(COL.count) As String
   Dim i As Long
   Dim sBudgetYear As String
   Dim cls As clsPipeData

   LoadData = False

   mCArray.Clear
      
   sBudgetYear = Trim$(cboBudgetYear.text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_LstRepAccGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "HEADER_ROW_COUNT"))


   Set cls = New clsPipeData
   
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.count, rcode)

   Call cls.SetValue(COL.GROUP_TYPE, "GROUP_TYPE")
   Call cls.SetValue(COL.BUDGET_TYPE, "BUDGET_TYPE")
   Call cls.SetValue(COL.ACC_GROUP_NAME, "ACC_GROUP_NAME")
   Call cls.SetValue(COL.CREATE_USER, "CREATE_USER")
   Call cls.SetValue(COL.CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL.UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(COL.UPDATE_DATETIME, "UPDATE_DATETIME")
   Call cls.SetValue(COL.ACC_GROUP_ID, "ACC_GROUP_ID")


   For i = 0 To Rowcount - 1
      pData(COL.GROUP_TYPE) = cls.GetValue(COL.GROUP_TYPE)
      pData(COL.BUDGET_TYPE) = cls.GetValue(COL.BUDGET_TYPE)
      pData(COL.ACC_GROUP_NAME) = cls.GetValue(COL.ACC_GROUP_NAME)
      pData(COL.ACC_GROUP_ID) = cls.GetValue(COL.ACC_GROUP_ID)
      pData(COL.CREATE_USER) = cls.GetValue(COL.CREATE_USER)
      pData(COL.CREATE_DATETIME) = ThaiDate(cls.GetValue(COL.CREATE_DATETIME))
      pData(COL.UPDATE_USER) = cls.GetValue(COL.UPDATE_USER)
      pData(COL.UPDATE_DATETIME) = ThaiDate(cls.GetValue(COL.UPDATE_DATETIME))
      
      Select Case pData(COL.GROUP_TYPE)
         Case "A"
            pData(COL.GROUP_TYPE) = A_GROUP_TYPE
         Case "B"
            pData(COL.GROUP_TYPE) = B_GROUP_TYPE
         Case "E"
            pData(COL.GROUP_TYPE) = E_GROUP_TYPE
         Case "I"
            pData(COL.GROUP_TYPE) = I_GROUP_TYPE
      End Select
      
      Select Case pData(COL.BUDGET_TYPE)
         Case CONST_BUDGET_TYPE_P
            pData(COL.BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_P
         Case CONST_BUDGET_TYPE_O
            pData(COL.BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_O
         Case CONST_BUDGET_TYPE_I
            pData(COL.BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_I
         Case CONST_BUDGET_TYPE_H
            pData(COL.BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_H
         Case CONST_BUDGET_TYPE_E
            pData(COL.BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_E
         Case "R"
            pData(COL.BUDGET_TYPE) = R_BUDGET_TYPE
         Case "X"
            pData(COL.BUDGET_TYPE) = X_BUDGET_TYPE
      End Select
                 
      mCArray.Add pData
   Next i

   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS181 = Nothing
   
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

Call FocusGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub optGroupType_Click(Index As Integer)
On Error GoTo ErrHandle

   Select Case Index
      Case i
         AdjustBudgetType ("I")
      Case a
         AdjustBudgetType ("A")
      Case E
         AdjustBudgetType ("E")
      Case b
         AdjustBudgetType ("B")
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optGroupType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub AdjustBudgetType(value As String)
On Error GoTo ErrHandle
   
   cboBudgetType.Clear
   
   Select Case value
      Case "I"
         cboBudgetType.AddItem "รายได้ค่าเช่า"
         cboBudgetType.AddItem "รายได้อื่นๆ"
         cboBudgetType.listindex = 0
      Case "E"
         cboBudgetType.AddItem "งบบุคลากร"
         cboBudgetType.AddItem "งบดำเนินงาน"
         cboBudgetType.AddItem "งบลงทุน"
         cboBudgetType.AddItem "งบลงทุนอื่น"
         cboBudgetType.AddItem "งบรายจ่ายอื่น"
         cboBudgetType.listindex = 0
      Case "A"
         cboBudgetType.AddItem "-"
         cboBudgetType.listindex = 0
      Case "B"
         cboBudgetType.AddItem "-"
         cboBudgetType.listindex = 0
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AdjustBudgetType")
   Err.Raise gErrhandler.LastErrNo, "AdjustBudgetType", gErrhandler.LastErrMsg
End Sub

Private Sub cboBudgetYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      GoTo BEFORE_EXIT
   End If
   iModeList = Initial
   iMode = Initial
   Call ClearField
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   If Len(Trim$(cboBudgetYear.text)) <> 4 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not LoadData Then
      iMode = Initial
      If Not mLock Is Nothing Then mLock.UnlockUI
      If cboBudgetYear.Enabled Then cboBudgetYear.SetFocus
   Else
      iMode = Ready
      If Not mLock Is Nothing Then mLock.UnlockUI
      If grdData.Enabled Then grdData.SetFocus
   End If
      
BEFORE_EXIT:
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBudgetYear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iModeList = Initial
   If Not LoadData Then
      iMode = Initial
      If Not mLock Is Nothing Then mLock.UnlockUI
      If cboBudgetYear.Enabled Then cboBudgetYear.SetFocus
   Else
      iMode = Ready
      If Not mLock Is Nothing Then mLock.UnlockUI
      If grdData.Enabled Then grdData.SetFocus
   End If
   
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboBudgetYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   If KeyAscii = vbKeyBack Then
      GoTo BEFORE_EXIT
   End If
         
   If Not (KeyAscii >= vbKey0 And KeyAscii <= vbKey9) Then
      KeyAscii = 0
   End If
      
   If Len(cboBudgetYear.text) >= 4 Then
      If cboBudgetYear.SelLength = 0 Then
         KeyAscii = 0
         GoTo BEFORE_EXIT
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboBudgetYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.text = ""
      End If
      If TypeOf obj Is CheckBox Then
         obj.value = 1
      End If
   Next obj
   
   'cboType.listindex = -1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   '---------------- COMMAND ---------------
   Select Case Mode
      Case Initial
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdCopy.Visible = False
         cmdCopy.Enabled = False
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         cmdAccountDetail.Visible = False
         cmdAccountDetail.Enabled = False
         
      Case Add
         cmdAdd.Visible = True
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdCopy.Visible = False
         cmdCopy.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         cmdAccountDetail.Visible = False
         cmdAccountDetail.Enabled = False
         
      
      Case edit
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         cmdEdit.Visible = True
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdCopy.Visible = False
         cmdCopy.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         cmdAccountDetail.Visible = False
         cmdAccountDetail.Enabled = False
      
      Case Ready
         cmdAdd.Visible = True
         cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.Visible = True
         cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
         cmdDelete.Visible = True
         cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
         cmdCopy.Visible = True
         cmdCopy.Enabled = cBoolTag(cmdCopy.tag)
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         cmdAccountDetail.Visible = True
         cmdAccountDetail.Enabled = True
   
   End Select
   
' ---------------- CONTROL ---------------
   Select Case Mode
      Case Initial
         cboBudgetYear.Enabled = True
         Call setControl(False)

      Case Add
         If cboBudgetYear.ListCount > 0 Then
            cboBudgetYear.Enabled = False
         Else
            cboBudgetYear.Enabled = True
         End If
         Call setControl(True)

      Case edit
         cboBudgetYear.Enabled = False
         Call setControl(True)

      Case Ready
         cboBudgetYear.Enabled = True
         Call setControl(False)
   End Select
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub setControl(pFlag As Boolean)
On Error GoTo ErrHandle

   cboBudgetType.Enabled = pFlag
   
   optGroupType(a).Enabled = pFlag
   optGroupType(b).Enabled = pFlag
   optGroupType(E).Enabled = pFlag
   optGroupType(i).Enabled = pFlag

   txtAccDetail.Enabled = pFlag

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setControl")
   Err.Raise gErrhandler.LastErrNo, "setControl", gErrhandler.LastErrMsg
End Sub


Private Sub SetListMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle
   Select Case Mode
      Case Initial
         cmdAddList.Visible = False: cmdAddList.Enabled = False
         cmdEditList.Visible = False: cmdEditList.Enabled = False
         cmdDeleteList.Visible = False: cmdDeleteList.Enabled = False
         cmdSaveList.Visible = False: cmdSaveList.Enabled = False
         cmdCancelList.Visible = False: cmdCancelList.Enabled = False
         grdData.Enabled = True

      Case Add
         cmdAddList.Visible = True: cmdAddList.Enabled = False
         cmdEditList.Visible = False: cmdEditList.Enabled = False
         cmdDeleteList.Visible = False: cmdDeleteList.Enabled = False
         cmdSaveList.Visible = True: cmdSaveList.Enabled = True
         cmdCancelList.Visible = True: cmdCancelList.Enabled = True
         
         grdData.Enabled = False

      Case Ready
         cmdAddList.Visible = True
         cmdAddList.Enabled = True
         
         If grdData.Rowcount > 0 Then
            cmdEditList.Visible = True: cmdEditList.Enabled = True
            cmdDeleteList.Visible = True: cmdDeleteList.Enabled = True
            Call setControl(True)
         Else
            cmdEditList.Visible = False: cmdEditList.Enabled = False
            cmdDeleteList.Visible = False: cmdDeleteList.Enabled = False
            Call setControl(False)
         End If
         
         cmdSaveList.Visible = False: cmdSaveList.Enabled = False
         cmdCancelList.Visible = False: cmdCancelList.Enabled = False
         
         grdData.Enabled = True

   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetListMode")
   Err.Raise gErrhandler.LastErrNo, "SetListMode", gErrhandler.LastErrMsg
End Sub

Private Function LoadCboData(Optional ShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim lng_ColCount As Long
   Dim lng_ColBudGetYear As Long
   
   lng_ColCount = 1
   lng_ColBudGetYear = 0

   '----------------- Combo Budget Year ----------------
   LoadCboData = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstRepAccGroupBudgetYear", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , ShowMsg) Then GoTo BEFORE_EXIT
   
   cboBudgetYear.Clear
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   If Rowcount = 0 Then GoTo BEFORE_EXIT
    
   Set cls = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, lng_ColCount, rcode)
   Call cls.SetValue(lng_ColBudGetYear, "BUDGET_YEAR")

   For i = 0 To Rowcount - 1
      cboBudgetYear.AddItem cls.GetValue(lng_ColBudGetYear)
   Next i
   

   LoadCboData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboData")
   Err.Raise gErrhandler.LastErrNo, "LoadCboData", gErrhandler.LastErrMsg
End Function

Private Sub FocusGrid()
On Error GoTo ErrHandle
Dim row As Long
   
   row = grdData.row

   If row <= 0 Then
      cmdDelete.Enabled = False
      cmdEdit.Enabled = False
      GoTo BEFORE_EXIT
   Else
      cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
      cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
   End If
   
   
      txtCreateUser.text = mCArray(row, COL.CREATE_USER)
      txtCreateDate.text = mCArray(row, COL.CREATE_DATETIME)
      txtUpdateUser.text = mCArray(row, COL.UPDATE_USER)
      txtUpdateDate.text = mCArray(row, COL.UPDATE_DATETIME)
      txtAccDetail.text = mCArray(row, COL.ACC_GROUP_NAME)
       
    Select Case mCArray(row, COL.GROUP_TYPE)
         Case A_GROUP_TYPE
            optGroupType(a) = True
         Case B_GROUP_TYPE
            optGroupType(b) = True
         Case E_GROUP_TYPE
            optGroupType(E) = True
         Case I_GROUP_TYPE
            optGroupType(i) = True
      End Select
      
      Select Case mCArray(row, COL.BUDGET_TYPE)
      Case CONST_TEXT_BUDGET_TYPE_P
         cboBudgetType.listindex = 0
      Case CONST_TEXT_BUDGET_TYPE_O
         cboBudgetType.listindex = 1
      Case CONST_TEXT_BUDGET_TYPE_I
         cboBudgetType.listindex = 2
      Case CONST_TEXT_BUDGET_TYPE_H
         cboBudgetType.listindex = 3
      Case CONST_TEXT_BUDGET_TYPE_E
         cboBudgetType.listindex = 4
      Case R_BUDGET_TYPE
         cboBudgetType.listindex = 0
      Case X_BUDGET_TYPE
         cboBudgetType.listindex = 1
      End Select
   
   'cboLocation.text = GetLocation_StatusName(ItemAccountArray(row, COL_SUB_ACCOUNT.USE_LOCATION))
      
'   If ItemAccountArray(row, COL_SUB_ACCOUNT.Status) = "Y" Then
'      ChkItemAccountStatus.value = vbChecked
'   Else
'      ChkItemAccountStatus.value = vbUnchecked
'   End If
'
'   Call CloneMarray(mChildCollection.Item(row), ChildAccountArray)
'
'   txtCreateUser.text = ItemAccountArray(row, COL_SUB_ACCOUNT.Create_User)
'   txtUpdateUser.text = ItemAccountArray(row, COL_SUB_ACCOUNT.Update_User)
'   txtCreateDate.text = UserDate(ItemAccountArray(row, COL_SUB_ACCOUNT.CREATE_DATETIME))
'   txtUpdateDate.text = UserDate(ItemAccountArray(row, COL_SUB_ACCOUNT.UPDATE_DATETIME))
'
'   mCGridEX_ChildAccount.Rebind

'   If ChildAccountArray.ItemCount > 0 Then
'      Call SetMode_Child(Ready)
'      Call FocusGridDetail
'   Else
'      Call SetMode_Child(Initial)
'   End If
   
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   Err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      Call ClearField
      cboBudgetYear.text = ""
      If grdData.Rowcount > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      End If
      iMode = Initial
      iModeList = Initial
   ElseIf iMode = edit Then
      If Not LoadData Then
         iMode = Initial
         iModeList = Initial
      Else
         iMode = Ready
         iModeList = Initial
      End If
   End If
   
   Call SetLocalMode(iMode)
   Call SetListMode(iModeList)
   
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

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim i As Long

   Dim sBUDGET_YEAR As String
   Dim sROW_COUNT As String
   Dim sBUDGET_TYPE As String
   Dim sFROM_MIS_FLAG As String
   Dim sStatus As String
   Dim sGROUP_TYPE As String

   SaveData = False

   sBUDGET_YEAR = Trim$(cboBudgetYear.text)
   sROW_COUNT = mCArray.ItemCount
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT_H", sROW_COUNT) Then GoTo BEFORE_EXIT
   
               For i = 0 To sROW_COUNT - 1
               
                                    Select Case mCArray(i + 1, COL.GROUP_TYPE)
                                       Case A_GROUP_TYPE
                                          sGROUP_TYPE = "A"
                                       Case B_GROUP_TYPE
                                          sGROUP_TYPE = "B"
                                       Case E_GROUP_TYPE
                                          sGROUP_TYPE = "E"
                                       Case I_GROUP_TYPE
                                          sGROUP_TYPE = "I"
                                    End Select
                              
                                    Select Case mCArray(i + 1, COL.BUDGET_TYPE)
                                          Case CONST_TEXT_BUDGET_TYPE_P
                                             sBUDGET_TYPE = CONST_BUDGET_TYPE_P
                                          Case CONST_TEXT_BUDGET_TYPE_O
                                             sBUDGET_TYPE = CONST_BUDGET_TYPE_O
                                          Case CONST_TEXT_BUDGET_TYPE_I
                                             sBUDGET_TYPE = CONST_BUDGET_TYPE_I
                                          Case CONST_TEXT_BUDGET_TYPE_H
                                             sBUDGET_TYPE = CONST_BUDGET_TYPE_H
                                          Case CONST_TEXT_BUDGET_TYPE_E
                                             sBUDGET_TYPE = CONST_BUDGET_TYPE_E
                                          Case R_BUDGET_TYPE
                                             sBUDGET_TYPE = "R"
                                          Case X_BUDGET_TYPE
                                             sBUDGET_TYPE = "X"
                                          Case ""
                                             sBUDGET_TYPE = "-"
                                          Case "-"
                                             sBUDGET_TYPE = "-"
                                    End Select
                              
                        If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
                        If Not SASDAddVar_Array(gSaSc, pSASD, "ACC_GROUP_ID", mCArray(i + 1, COL.ACC_GROUP_ID), i) Then GoTo BEFORE_EXIT
                        If Not SASDAddVar_Array(gSaSc, pSASD, "GROUP_TYPE", sGROUP_TYPE, i) Then GoTo BEFORE_EXIT
                        If Not SASDAddVar_Array(gSaSc, pSASD, "ACC_GROUP_NAME", mCArray(i + 1, COL.ACC_GROUP_NAME), i) Then GoTo BEFORE_EXIT
                        If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_TYPE", sBUDGET_TYPE, i) Then GoTo BEFORE_EXIT
               Next i

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A1_InsRepAccGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else: iMode = edit
      If Not modUtil.CallService(gSaSc, "A1_UpdRepAccGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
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

Private Sub cmdEditList_Click()
On Error GoTo ErrHandle

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray(grdData.row, COL.ACC_GROUP_NAME) = txtAccDetail.text
   
         If optGroupType(i) = True Then mCArray(grdData.row, COL.GROUP_TYPE) = I_GROUP_TYPE
         If optGroupType(a) = True Then mCArray(grdData.row, COL.GROUP_TYPE) = A_GROUP_TYPE
         If optGroupType(E) = True Then mCArray(grdData.row, COL.GROUP_TYPE) = E_GROUP_TYPE
         If optGroupType(b) = True Then mCArray(grdData.row, COL.GROUP_TYPE) = B_GROUP_TYPE
         
         If cboBudgetType.listindex = 0 And optGroupType(b) Then mCArray(grdData.row, COL.BUDGET_TYPE) = "-"
         If cboBudgetType.listindex = 0 And optGroupType(a) Then mCArray(grdData.row, COL.BUDGET_TYPE) = "-"
         If cboBudgetType.listindex = 0 And optGroupType(i) Then mCArray(grdData.row, COL.BUDGET_TYPE) = R_BUDGET_TYPE
         If cboBudgetType.listindex = 1 And optGroupType(i) Then mCArray(grdData.row, COL.BUDGET_TYPE) = X_BUDGET_TYPE
         If cboBudgetType.listindex = 0 And optGroupType(E) Then mCArray(grdData.row, COL.BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_P
         If cboBudgetType.listindex = 1 And optGroupType(E) Then mCArray(grdData.row, COL.BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_O
         If cboBudgetType.listindex = 2 And optGroupType(E) Then mCArray(grdData.row, COL.BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_I
         If cboBudgetType.listindex = 3 And optGroupType(E) Then mCArray(grdData.row, COL.BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_H
         If cboBudgetType.listindex = 4 And optGroupType(E) Then mCArray(grdData.row, COL.BUDGET_TYPE) = CONST_TEXT_BUDGET_TYPE_E
   
   Call mCGridEX.RefreshRowIndex(grdData.row)
   grdData.row = mCArray.FindPattern(COL.ACC_GROUP_NAME, txtAccDetail.text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sBUDGET_YEAR As String

   DeleteData = False
   
   sBUDGET_YEAR = Trim$(cboBudgetYear.text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_DelRepAccGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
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

Private Function CopyData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sBUDGET_YEAR As String

   CopyData = False
   
   sBUDGET_YEAR = Trim$(cboBudgetYear.text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_InsLastRepAccGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   CopyData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CopyData")
   Err.Raise gErrhandler.LastErrNo, "CopyData", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim i As Long
   
   If cboBudgetType.listindex < 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กลุ่มบัญชี", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboBudgetType.Enabled Then cboBudgetType.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtAccDetail.text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "กลุ่มบัญชีย่อย", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtAccDetail.Enabled Then txtAccDetail.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   If iModeList = Add Then
      i = 0
   ElseIf iModeList = Initial Or iModeList = Ready Then
      i = grdData.row
   End If
   
   If Not ChkDupGridData(mCArray, txtAccDetail.text, i, COL.ACC_GROUP_NAME, "กลุ่มบัญชีย่อย") Then
      mLock.UnlockUI
      If txtAccDetail.Enabled Then txtAccDetail.SetFocus
      GoTo BEFORE_EXIT
   End If


   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   cboBudgetYear.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   optGroupType(0).tabIndex = Index
   Index = Index + 1
   optGroupType(1).tabIndex = Index
   Index = Index + 1
   optGroupType(2).tabIndex = Index
   Index = Index + 1
   optGroupType(3).tabIndex = Index
   Index = Index + 1
   cboBudgetType.tabIndex = Index
   Index = Index + 1
   txtAccDetail.tabIndex = Index
   Index = Index + 1
   cmdAddList.tabIndex = Index
   Index = Index + 1
   cmdEditList.tabIndex = Index
   Index = Index + 1
   cmdDeleteList.tabIndex = Index
   Index = Index + 1
   cmdSaveList.tabIndex = Index
   Index = Index + 1
   cmdCancelList.tabIndex = Index
   Index = Index + 1
   
   cmdAdd.tabIndex = Index
   Index = Index + 1
   cmdEdit.tabIndex = Index
   Index = Index + 1
   cmdDelete.tabIndex = Index
   Index = Index + 1
   cmdCopy.tabIndex = Index
   Index = Index + 1
   cmdAccountDetail.tabIndex = Index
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

Private Function CheckAccount() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim useOrgId As String
   Dim useOrgCenter As String
   Dim budgetYear As String

   pSASD = gSaSc.SASDAlloc
   useOrgId = gUser.ORG_ID
   useOrgCenter = gUser.ORG_CENTER
   budgetYear = cboBudgetYear.text
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", useOrgCenter) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", budgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", useOrgId) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "A5_LstAccountLookup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   Rowcount = val(gSaSc.SASDGetValue(rcode, "ROW_COUNT"))

   If Rowcount <= 0 Then
          CheckAccount = False
   Else
          CheckAccount = True
   End If


BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "checkAccount")
   Err.Raise gErrhandler.LastErrNo, "checkAccount", gErrhandler.LastErrMsg
End Function
