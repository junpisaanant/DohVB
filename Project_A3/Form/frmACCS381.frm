VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS381 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   12
      Top             =   6690
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   11
      Top             =   6690
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   10
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   9
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   8
      Top             =   6690
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6615
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   11655
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   1545
         Left            =   120
         TabIndex        =   20
         Top             =   4530
         Width           =   11415
         Begin VB.CheckBox ChkStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   285
            Left            =   2280
            TabIndex        =   3
            Top             =   1110
            Width           =   2235
         End
         Begin VB.ComboBox cboMoney_type 
            Height          =   315
            ItemData        =   "frmACCS381.frx":0000
            Left            =   2280
            List            =   "frmACCS381.frx":000A
            Style           =   2  'Dropdown List
            TabIndex        =   1
            Top             =   300
            Width           =   1200
         End
         Begin EMS.SmartTextBox txtMoney_amt 
            Height          =   315
            Left            =   2280
            TabIndex        =   2
            Top             =   690
            Width           =   1200
            _ExtentX        =   2117
            _ExtentY        =   556
            Alignment       =   1
            NoChange        =   -1  'True
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   2
            MaxLength       =   16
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
         Begin VB.Label Label1 
            BackColor       =   &H00FFFFFF&
            Caption         =   "บาท"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   3600
            TabIndex        =   23
            Top             =   735
            Width           =   1455
         End
         Begin VB.Label lblMoney_type 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภท "
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   660
            TabIndex        =   22
            Top             =   330
            Width           =   1545
         End
         Begin VB.Label lblMoney_amt 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "มูลค่า "
            ForeColor       =   &H00FF0000&
            Height          =   315
            Left            =   750
            TabIndex        =   21
            Top             =   735
            Width           =   1455
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   495
         Left            =   60
         TabIndex        =   15
         Top             =   6030
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   135
            Width           =   2055
            _ExtentX        =   3625
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   135
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
            Locked          =   -1  'True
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
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   19
            Top             =   180
            Width           =   555
         End
         Begin VB.Label lblCreateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   18
            Top             =   180
            Width           =   855
         End
         Begin VB.Label lblUpdateDate 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   17
            Top             =   180
            Width           =   915
         End
         Begin VB.Label lblUpdateUser 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   16
            Top             =   180
            Width           =   735
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4275
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   11400
         _ExtentX        =   20108
         _ExtentY        =   7541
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
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmACCS381.frx":001E
         FormatStyle(2)  =   "frmACCS381.frx":017A
         FormatStyle(3)  =   "frmACCS381.frx":022A
         FormatStyle(4)  =   "frmACCS381.frx":02DE
         FormatStyle(5)  =   "frmACCS381.frx":03B6
         FormatStyle(6)  =   "frmACCS381.frx":046E
         ImageCount      =   0
         PrinterProperties=   "frmACCS381.frx":054E
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   13
      Top             =   6690
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS381"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS381"
Private Const SCREEN_ID = "ACCS381"
Private Const TITLE_NAME = "ชนิดธนบัตรและเหรียญ"
Private CountAct As Long
Private iMode As Enum_ScrMode
Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private tempMoneyID As String
Private tempRow As Integer
Private mMoneyTypeID As String

Private Enum col
   MONEY_TYPE = 0
   MONEY_AMT
   Status
   Create_User
   create_datetime
   Update_User
   update_datetime
   Money_type_id
   count
End Enum

Dim blnEOF As Boolean

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Add
   Call SetControl(True)
   Call SetMode(Me, iMode)
   Call ClearField
   mLock.UnlockUI: If cboMoney_type.Enabled Then cboMoney_type.SetFocus
   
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
      Call FillData
   End If
   
   Call SetMode(Me, iMode)
   Call SetControl(False)

   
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
      Call FillData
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   Call SetControl(True)
   Call SetMode(Me, iMode)
   mLock.UnlockUI: If cboMoney_type.Enabled Then cboMoney_type.SetFocus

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
   
   
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   
   Call LoadData
   
   If iMode = Add Then
      grdData.row = mCArray.FindPattern(col.Money_type_id, mMoneyTypeID)
   ElseIf iMode = edit Then
      Call HilightGridIndex(tempRow)
   End If
   
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   
   Call FillData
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
   Call InitForm_Style(Me, True, True)
   Call initGrid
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภท", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มูลค่า", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 1, jgexAlignCenter)
   
   m_TotalWidth = 4
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(col.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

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
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData
Dim sStatus As String
Dim sMoneyType As String

   LoadData = False
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A3_LstMoneyType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))

   Set cls = New clsPipeData
   Call cls.Init(gSaSc, ColumnPipe, Rowcount, col.count, rcode)
   Call cls.SetValue(col.MONEY_TYPE, "MONEY_TYPE")
   Call cls.SetValue(col.MONEY_AMT, "MONEY_AMT")
   Call cls.SetValue(col.Status, "STATUS")
   Call cls.SetValue(col.Create_User, "CREATE_USER")
   Call cls.SetValue(col.create_datetime, "CREATE_DATETIME")
   Call cls.SetValue(col.Update_User, "UPDATE_USER")
   Call cls.SetValue(col.update_datetime, "UPDATE_DATETIME")
   Call cls.SetValue(col.Money_type_id, "MONEY_TYPE_ID")

   mCArray.Clear
   ReDim pData(col.count) As String
   For i = 0 To Rowcount - 1
      
      sMoneyType = cls.GetValue(col.MONEY_TYPE)
      Select Case sMoneyType
      Case 1
         pData(col.MONEY_TYPE) = "ธนบัตร"
      Case 2
         pData(col.MONEY_TYPE) = "เหรียญ"
      End Select
   
      pData(col.MONEY_AMT) = Format_Number(cls.GetValue(col.MONEY_AMT))
      
      sStatus = cls.GetValue(col.Status)
      Select Case sStatus
      Case "Y"
         pData(col.Status) = "ใช้งาน"
      Case "N"
         pData(col.Status) = "ยกเลิก"
      End Select

      pData(col.Create_User) = cls.GetValue(col.Create_User)
      pData(col.create_datetime) = modDate.UserDateToThai(cls.GetValue(col.create_datetime))
      pData(col.Update_User) = cls.GetValue(col.Update_User)
      pData(col.update_datetime) = modDate.UserDateToThai(cls.GetValue(col.update_datetime))
      pData(col.Money_type_id) = cls.GetValue(col.Money_type_id)
      
      If pData(col.Money_type_id) = tempMoneyID Then
         tempRow = i + 1
      End If
      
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

Private Sub HilightGridIndex(Index As Integer)

grdData.row = Index

End Sub

Private Sub FillData()
On Error GoTo ErrHandle

   Dim i As Long
   If mCArray.ItemCount <= 0 Then GoTo BEFORE_EXIT
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   i = grdData.row


   cboMoney_type.Text = mCArray(grdData.row, col.MONEY_TYPE)
   txtMoney_amt.Text = mCArray(grdData.row, col.MONEY_AMT)
   If mCArray.data(i, col.Status) = ACTIVE_NAME Then
      ChkStatus.value = 1
   Else
      ChkStatus.value = 0
   End If
   
   txtCreateUser.Text = mCArray(grdData.row, col.Create_User)
   txtCreateDate.Text = mCArray(grdData.row, col.create_datetime)
   txtUpdateUser.Text = mCArray(grdData.row, col.Update_User)
   txtUpdateDate.Text = mCArray(grdData.row, col.update_datetime)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "SetFocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS381 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub grdData_RowColChange(ByVal lastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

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
   Err.Raise gErrhandler.LastErrNo, "SetControl", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
   Next obj
   
   cboMoney_type.listindex = -1
   ChkStatus.value = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False

   If Trim$(cboMoney_type.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMoney_type.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboMoney_type.Visible And cboMoney_type.Enabled Then cboMoney_type.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtMoney_amt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblMoney_amt.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtMoney_amt.Visible And txtMoney_amt.Enabled Then txtMoney_amt.SetFocus
      GoTo BEFORE_EXIT
   End If
   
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
   Dim sMoneyTypeID As String
   Dim sMoneyType As String
   Dim sMoneyAmt As String
   Dim sStatus As String
   Dim pMsgDetail  As String
   Dim pMsg As String
   Dim pCode As String
   Dim i As Long

   SaveData = False


   sMoneyType = GetListIndexByText(cboMoney_type)
   Select Case sMoneyType
      Case 0 '"ธนบัตร"
         sMoneyType = 1
      Case 1 '"เหรียญ"
         sMoneyType = 2
   End Select
   
   sMoneyAmt = Format(Trim$(txtMoney_amt.Text), "####.#0")

   If ChkStatus.value = 1 Then
      sStatus = "Y" '"ใช้งาน"
   Else
      sStatus = "N" '"ยกเลิก"
   End If

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONEY_TYPE", sMoneyType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONEY_AMT", sMoneyAmt) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", sStatus) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.ORG_NAME) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A3_InsMoneyType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
      mMoneyTypeID = SASDGetValue(gSaSc, rcode, "MONEY_TYPE_ID")
   Else: iMode = edit
      sMoneyTypeID = Trim$(mCArray.data(grdData.row, col.Money_type_id))
      tempMoneyID = sMoneyTypeID
      If Not SASDAddVar(gSaSc, pSASD, "MONEY_TYPE_ID", sMoneyTypeID) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A3_UpdMoneyType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If

   SaveData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function


Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sMoneyTypeID As String
   Dim sOrgID As String

   DeleteData = False
   
   sMoneyTypeID = Trim$(mCArray.data(grdData.RowIndex(grdData.row), col.Money_type_id))
   sOrgID = gUser.ORG_ID

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MONEY_TYPE_ID", sMoneyTypeID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sOrgID) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A3_DelMoneyType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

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
