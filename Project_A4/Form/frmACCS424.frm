VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS424 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7740
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12090
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7740
   ScaleWidth      =   12090
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2730
      TabIndex        =   4
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   30
      TabIndex        =   3
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   2
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   0
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10320
      TabIndex        =   1
      Top             =   6705
      Width           =   1305
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   11685
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   345
         Left            =   60
         TabIndex        =   6
         Top             =   6210
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   0
            Width           =   1875
            _extentx        =   3307
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS424.frx":0000
            textfont        =   "frmACCS424.frx":002C
         End
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3510
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   0
            Width           =   1875
            _extentx        =   3307
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS424.frx":0058
            textfont        =   "frmACCS424.frx":0084
            alignment       =   2
            alignment       =   2
         End
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   0
            Width           =   1875
            _extentx        =   3307
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS424.frx":00B0
            textfont        =   "frmACCS424.frx":00DC
         End
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9660
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   0
            Width           =   1875
            _extentx        =   3307
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   14737632
            disableforecolor=   0
            enabled         =   0
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS424.frx":0108
            textfont        =   "frmACCS424.frx":0134
            alignment       =   2
            alignment       =   2
         End
         Begin VB.Label Label38 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5700
            TabIndex        =   14
            Top             =   0
            Width           =   735
         End
         Begin VB.Label Label25 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8640
            TabIndex        =   13
            Top             =   0
            Width           =   915
         End
         Begin VB.Label Label48 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2820
            TabIndex        =   12
            Top             =   0
            Width           =   855
         End
         Begin VB.Label Label49 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   11
            Top             =   0
            Width           =   555
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   5955
         Left            =   90
         TabIndex        =   15
         Top             =   150
         Width           =   11445
         Begin VB.CheckBox chkUserflagAccs424 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   375
            Left            =   2160
            TabIndex        =   24
            Top             =   5370
            Width           =   855
         End
         Begin GridEX20.GridEX grdData 
            Height          =   3855
            Left            =   60
            TabIndex        =   16
            Top             =   150
            Width           =   11250
            _ExtentX        =   19844
            _ExtentY        =   6800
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
            FormatStyle(1)  =   "frmACCS424.frx":0160
            FormatStyle(2)  =   "frmACCS424.frx":02BC
            FormatStyle(3)  =   "frmACCS424.frx":036C
            FormatStyle(4)  =   "frmACCS424.frx":0420
            FormatStyle(5)  =   "frmACCS424.frx":04F8
            FormatStyle(6)  =   "frmACCS424.frx":05B0
            FormatStyle(7)  =   "frmACCS424.frx":0690
            ImageCount      =   0
            PrinterProperties=   "frmACCS424.frx":06B0
         End
         Begin EMS.SmartTextBox txtTypenameAccs424 
            Height          =   315
            Left            =   2190
            TabIndex        =   17
            Top             =   4530
            Width           =   8265
            _extentx        =   14579
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   100
            maxvalue        =   50
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS424.frx":0888
            textfont        =   "frmACCS424.frx":08B4
         End
         Begin EMS.SmartTextBox txtTypecodeAccs424 
            Height          =   315
            Left            =   2190
            TabIndex        =   22
            Top             =   4080
            Width           =   735
            _extentx        =   1296
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   4
            maxvalue        =   50
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS424.frx":08E0
            textfont        =   "frmACCS424.frx":090C
            alignment       =   2
            alignment       =   2
         End
         Begin EMS.SmartTextBox txtRemarkAccs424 
            Height          =   315
            Left            =   2190
            TabIndex        =   23
            Top             =   4980
            Width           =   8265
            _extentx        =   14579
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   250
            maxvalue        =   50
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS424.frx":0938
            textfont        =   "frmACCS424.frx":0964
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   26
            Top             =   0
            Width           =   0
         End
         Begin EMS.SmartTextBox txtTypeIDAccs424 
            Height          =   315
            Left            =   2190
            TabIndex        =   27
            Top             =   4080
            Visible         =   0   'False
            Width           =   735
            _extentx        =   1296
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   4
            maxvalue        =   50
            scrollbars      =   0
            tabonenter      =   0
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmACCS424.frx":0990
            textfont        =   "frmACCS424.frx":09BC
            alignment       =   1
            alignment       =   1
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            Height          =   285
            Left            =   1590
            TabIndex        =   25
            Top             =   5430
            Width           =   585
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1320
            TabIndex        =   20
            Top             =   5040
            Width           =   735
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสประเภทครุภัณฑ์"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   660
            TabIndex        =   19
            Top             =   4140
            Width           =   1395
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อประเภทครุภัณฑ์ "
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   510
            TabIndex        =   18
            Top             =   4590
            Width           =   1545
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10320
      TabIndex        =   21
      Top             =   6705
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS424"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS424"
Private Const SCREEN_ID = "ACCS424"
Private Const TITLE_NAME = " ข้อมูลประเภทครุภัณฑ์ กลุ่มเครื่องใช้สำนักงาน"
Private CountAct As Long

Private Const Y_USEFLAG = "ใช้งาน"
Private Const N_USEFLAG = "ยกเลิก"

Private iMode As Enum_ScrMode
Private iModeList As Enum_ScrMode
Private mCGridEX As CGridEX
Private mCArray As CgrdArray

Private Enum col
   OFF_EQ_TYPE_CODE
   OFF_EQ_TYPE_NAME
   USE_FLAG
   Remark
   OFF_EQ_TYPE_ID
   CREATE_USER
   CREATE_DATETIME
   UPDATE_USER
   UPDATE_DATETIME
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
   Call SetTabIndex
   
   If Not LoadData Then
      iMode = initial
      Call SetLocalMode(iMode)
      GoTo BEFORE_EXIT
   Else
      iMode = Ready
      Call SetLocalMode(iMode)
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

Private Sub DoExit()
   On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
   On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทครุภัณฑ์", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อประเภทครุภัณฑ์", 10, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 15, jgexAlignLeft)
   
   m_TotalWidth = 33
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(col.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   '   mCGridEX.ColumnFormat(CONST_1 + 1) = cfNone
   '   mCGridEX.ColumnFormat(CONST_2 + 1) = cfNone
   '   mCGridEX.ColumnFormat(CONST_3 + 1) = cfNone

   grdData.Columns(1).Width = 2055
   grdData.Columns(2).Width = 3660
   grdData.Columns(3).Width = 1380
   grdData.Columns(4).Width = 3480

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
   Dim pData(col.count) As String
   Dim i As Long
   Dim sBudgetYear As String
   Dim cls As clsPipeData

   LoadData = False

   mCArray.Clear

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A4_LstOffEqType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))

   Set cls = New clsPipeData

   Call cls.init(gSaSc, columnpipe, Rowcount, col.count, rcode)

   Call cls.SetValue(col.OFF_EQ_TYPE_ID, "OFF_EQ_TYPE_ID")
   Call cls.SetValue(col.OFF_EQ_TYPE_CODE, "OFF_EQ_TYPE_CODE")
   Call cls.SetValue(col.OFF_EQ_TYPE_NAME, "OFF_EQ_TYPE_NAME")
   Call cls.SetValue(col.Remark, "REMARK")
   Call cls.SetValue(col.USE_FLAG, "USE_FLAG")
   Call cls.SetValue(col.CREATE_USER, "CREATE_USER")
   Call cls.SetValue(col.UPDATE_DATETIME, "UPDATE_DATETIME")
   Call cls.SetValue(col.UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(col.CREATE_DATETIME, "CREATE_DATETIME")

   For i = 0 To Rowcount - 1
      pData(col.OFF_EQ_TYPE_ID) = cls.GetValue(col.OFF_EQ_TYPE_ID)
      pData(col.OFF_EQ_TYPE_CODE) = cls.GetValue(col.OFF_EQ_TYPE_CODE)
      pData(col.OFF_EQ_TYPE_NAME) = cls.GetValue(col.OFF_EQ_TYPE_NAME)
      pData(col.Remark) = cls.GetValue(col.Remark)
      pData(col.USE_FLAG) = cls.GetValue(col.USE_FLAG)
      If pData(col.USE_FLAG) = "Y" Then pData(col.USE_FLAG) = Y_USEFLAG Else pData(col.USE_FLAG) = N_USEFLAG
      
      pData(col.CREATE_USER) = cls.GetValue(col.CREATE_USER)
      pData(col.UPDATE_DATETIME) = ThaiDate(cls.GetValue(col.UPDATE_DATETIME))
      pData(col.UPDATE_USER) = cls.GetValue(col.UPDATE_USER)
      pData(col.CREATE_DATETIME) = ThaiDate(cls.GetValue(col.CREATE_DATETIME))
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
   Set frmACCS424 = Nothing
   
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

Private Sub ClearField()
   On Error GoTo ErrHandle

   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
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
      Case initial
         cmdAdd.Visible = True
         cmdAdd.Enabled = True
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False

      Case Add
         cmdAdd.Visible = True
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True

      Case Edit
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         cmdEdit.Visible = True
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True

      Case Ready
         cmdAdd.Visible = True
         cmdAdd.Enabled = True
         cmdEdit.Visible = True
         cmdEdit.Enabled = True
         cmdDelete.Visible = True
         cmdDelete.Enabled = True
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False

   End Select

   ' ---------------- CONTROL ---------------
   Select Case Mode
      Case initial
         Call setControl(False)

      Case Add
         Call setControl(True)

      Case Edit
         Call setControl(True)

      Case Ready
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

   txtTypecodeAccs424.Enabled = pFlag
   txtTypenameAccs424.Enabled = pFlag
   txtRemarkAccs424.Enabled = pFlag
   chkUserflagAccs424.Enabled = pFlag

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setControl")
   Err.Raise gErrhandler.LastErrNo, "setControl", gErrhandler.LastErrMsg
End Sub

Private Sub FocusGrid()
   On Error GoTo ErrHandle

   Dim row As Long
   
   row = grdData.row
   
   txtCreateUser.Text = mCArray(row, col.CREATE_USER)
   txtCreateDate.Text = mCArray(row, col.CREATE_DATETIME)
   txtUpdateUser.Text = mCArray(row, col.UPDATE_USER)
   txtUpdateDate.Text = mCArray(row, col.UPDATE_DATETIME)
   txtTypeIDAccs424.Text = mCArray(row, col.OFF_EQ_TYPE_ID)
   txtRemarkAccs424.Text = mCArray(row, col.Remark)
   txtTypecodeAccs424.Text = mCArray(row, col.OFF_EQ_TYPE_CODE)
   txtTypenameAccs424.Text = mCArray(row, col.OFF_EQ_TYPE_NAME)

   Select Case mCArray(row, col.USE_FLAG)
      Case Y_USEFLAG
         chkUserflagAccs424.value = 1
      Case N_USEFLAG
         chkUserflagAccs424.value = 0
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   Err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
   On Error GoTo ErrHandle

   iMode = Add
   
   Call ClearField
   
   txtTypecodeAccs424.Enabled = True
   txtTypenameAccs424.Enabled = True
   txtRemarkAccs424.Enabled = True
   chkUserflagAccs424.Enabled = True
   grdData.Enabled = False
   
   Call SetLocalMode(iMode)
   
   If txtTypecodeAccs424.Enabled Then txtTypecodeAccs424.SetFocus
   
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

   If Not mLock.LockUI Then
      Exit Sub
   End If
   grdData.Enabled = True
   If iMode = Add Then
      Call ClearField
      If grdData.Rowcount > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      Else
         iMode = initial
         Call SetLocalMode(iMode)
         GoTo BEFORE_EXIT:
      End If

   End If

   If Not LoadData Then
      iMode = initial
      If Not mLock Is Nothing Then mLock.UnlockUI
   Else
      iMode = Ready
      If Not mLock Is Nothing Then mLock.UnlockUI
      If grdData.Enabled Then grdData.SetFocus
   End If

   Call SetLocalMode(iMode)
   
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

Private Sub SetTabIndex()
   On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   grdData.tabIndex = Index
   Index = Index + 1
   txtTypecodeAccs424.tabIndex = Index
   Index = Index + 1
   txtTypenameAccs424.tabIndex = Index
   Index = Index + 1
   txtRemarkAccs424.tabIndex = Index
   Index = Index + 1
   chkUserflagAccs424.tabIndex = Index
   Index = Index + 1
   
   cmdAdd.tabIndex = Index
   Index = Index + 1
   cmdEdit.tabIndex = Index
   Index = Index + 1
   cmdDelete.tabIndex = Index
   Index = Index + 1
   
   cmdExit.tabIndex = Index
   Index = Index + 1
   cmdSave.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub cmdSave_Click()
   On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim str As String
   '==================================
   If Not validateData Then
      GoTo BEFORE_EXIT
   End If
   '==================================
   str = txtTypecodeAccs424.Text
   
   If Not SaveData Then
      '  txtTypecodeAccs424.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   '==================================
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   '==================================
   iMode = Ready
   grdData.row = mCArray.FindPattern(col.OFF_EQ_TYPE_CODE, str)
   Call SetLocalMode(iMode)
   grdData.Enabled = True
     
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

Private Function SaveData() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim i As Long

   Dim sEQtypecode As String
   Dim sEQtypeid As String
   Dim sEqtypename As String
   Dim sRemark As String
   Dim sEqid As String
   Dim sFROM_MIS_FLAG As String
   Dim retCode As Long
   Dim retMsg As String
   
   SaveData = False

   sEQtypecode = Trim$(txtTypecodeAccs424.Text)
   sEqtypename = Trim$(txtTypenameAccs424.Text)
   sEQtypeid = Trim$(txtTypeIDAccs424.Text)
   sRemark = Trim$(txtRemarkAccs424.Text)
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_TYPE_CODE", sEQtypecode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_TYPE_NAME", sEqtypename) Then GoTo BEFORE_EXIT
   
   If sRemark <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "REMARK", sRemark) Then GoTo BEFORE_EXIT
   End If
   
   If chkUserflagAccs424.value = 1 Then
      If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", "Y") Then GoTo BEFORE_EXIT
      Else: If Not SASDAddVar(gSaSc, pSASD, "USE_FLAG", "N") Then GoTo BEFORE_EXIT
   End If
   
   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A4_InsOffEqType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode, retCode, retMsg) Then
         If retCode = RET_DUPLICATE_DATA Then
            If SASDGetValue(gSaSc, rcode, "FIELD") = "OFF_EQ_TYPE_CODE" Then
               mLock.UnlockUI
               If txtTypecodeAccs424.Enabled And txtTypecodeAccs424.Visible Then txtTypecodeAccs424.SetFocus
            ElseIf SASDGetValue(gSaSc, rcode, "FIELD") = "OFF_EQ_TYPE_NAME" Then
               mLock.UnlockUI
               If txtTypenameAccs424.Enabled And txtTypenameAccs424.Visible Then txtTypenameAccs424.SetFocus
            End If
         End If
         GoTo BEFORE_EXIT
      End If
      Else: iMode = Edit
      If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_TYPE_ID", sEQtypeid) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A4_UpdOffEqType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode, retCode, retMsg) Then
         If retCode = RET_DUPLICATE_DATA Then
            If SASDGetValue(gSaSc, rcode, "FIELD") = "OFF_EQ_TYPE_CODE" Then
               mLock.UnlockUI
               If txtTypecodeAccs424.Enabled And txtTypecodeAccs424.Visible Then txtTypecodeAccs424.SetFocus
            ElseIf SASDGetValue(gSaSc, rcode, "FIELD") = "OFF_EQ_TYPE_NAME" Then
               mLock.UnlockUI
               If txtTypenameAccs424.Enabled And txtTypenameAccs424.Visible Then txtTypenameAccs424.SetFocus
            End If
         End If
         GoTo BEFORE_EXIT
      End If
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

Private Sub cmdEdit_Click()
   On Error GoTo ErrHandle

   iMode = Edit

   Call SetLocalMode(iMode)
   Call FocusGrid
   grdData.Enabled = False
   If txtTypecodeAccs424.Enabled Then txtTypecodeAccs424.SetFocus

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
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
   sDetail = " "
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearField
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If

   If Not LoadData Then
      iMode = initial
      Call SetLocalMode(iMode)
      GoTo BEFORE_EXIT
   Else
      iMode = Ready
      Call SetLocalMode(iMode)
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

Private Function DeleteData() As Boolean
   On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sEQtypeid As String

   DeleteData = False
   
   sEQtypeid = Trim$(txtTypeIDAccs424.Text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "OFF_EQ_TYPE_ID", sEQtypeid) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A4_DelOffEqType", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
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

Private Function validateData() As Boolean
   On Error GoTo ErrHandle

   validateData = False
   
   Dim i As Long

   If txtTypecodeAccs424.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสประเภทครุภัณฑ์", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtTypecodeAccs424.Enabled Then txtTypecodeAccs424.SetFocus
      GoTo BEFORE_EXIT
   End If

   If txtTypenameAccs424.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อประเภทครุภัณฑ์", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtTypenameAccs424.Enabled Then txtTypenameAccs424.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   '      If iMode = Add Then
   '            If Not ChkDupGridData(mCArray, txtTypecodeAccs424.Text, i, col.OFF_EQ_TYPE_CODE, "รหัสประเภทครุภัณฑ์") Then
   '            mLock.UnlockUI
   '            If txtTypecodeAccs424.enabled Then txtTypecodeAccs424.SetFocus
   '            GoTo BEFORE_EXIT
   '            End If
   '
   '            If Not ChkDupGridData(mCArray, txtTypenameAccs424.Text, i, col.OFF_EQ_TYPE_NAME, "ชื่อประเภทครุภัณฑ์") Then
   '            mLock.UnlockUI
   '            If txtTypenameAccs424.enabled Then txtTypenameAccs424.SetFocus
   '            GoTo BEFORE_EXIT
   '            End If
   '      End If

   validateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

