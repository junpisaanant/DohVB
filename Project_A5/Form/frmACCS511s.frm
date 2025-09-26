VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS511s 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ข้อมูลยอดคงเหลือของบัญชีเงินฝาก [ACCS511s]"
   ClientHeight    =   6285
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10875
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6285
   ScaleWidth      =   10875
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6255
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   10845
      Begin VB.CommandButton cmdSelect 
         Caption         =   "เลือก"
         Height          =   375
         Left            =   240
         TabIndex        =   10
         Top             =   5760
         Width           =   1215
      End
      Begin VB.CommandButton cmdExit 
         Caption         =   "ออก"
         Height          =   375
         Left            =   9450
         TabIndex        =   9
         Top             =   5760
         Width           =   1215
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2000
         Left            =   240
         TabIndex        =   1
         Top             =   120
         Width           =   10410
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   8910
            TabIndex        =   18
            Top             =   300
            Width           =   1215
         End
         Begin VB.ComboBox cboEndMonth 
            Height          =   315
            Left            =   2130
            Style           =   2  'Dropdown List
            TabIndex        =   17
            Top             =   1440
            Width           =   1455
         End
         Begin VB.ComboBox cboStartMonth 
            Height          =   315
            Left            =   2130
            Style           =   2  'Dropdown List
            TabIndex        =   16
            Top             =   1080
            Width           =   1455
         End
         Begin EMS.SmartTextBox txtEndYear 
            Height          =   315
            Left            =   3780
            TabIndex        =   15
            Top             =   1440
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin EMS.SmartTextBox txtStartYear 
            Height          =   315
            Left            =   3780
            TabIndex        =   14
            Top             =   1080
            Width           =   600
            _ExtentX        =   1058
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.ComboBox cboAccount 
            Height          =   315
            Left            =   2130
            Style           =   2  'Dropdown List
            TabIndex        =   12
            Top             =   720
            Width           =   4695
         End
         Begin VB.CommandButton cmdDivision 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   320
            Left            =   2835
            TabIndex        =   3
            Top             =   360
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   8910
            TabIndex        =   2
            Top             =   750
            Width           =   1215
         End
         Begin EMS.SmartTextBox txtDivision_Name 
            Height          =   315
            Left            =   3240
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   360
            Width           =   3540
            _ExtentX        =   6244
            _ExtentY        =   556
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
         Begin MSMask.MaskEdBox MskOrg 
            Height          =   315
            Left            =   2130
            TabIndex        =   20
            Top             =   360
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label lblEndYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "/"
            Height          =   195
            Left            =   3610
            TabIndex        =   13
            Top             =   1440
            Width           =   75
         End
         Begin VB.Label lblEndMonth 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ถึงเดือน / ปี"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1215
            TabIndex        =   8
            Top             =   1440
            Width           =   840
         End
         Begin VB.Label lblStartMonth 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ยอดคงเหลือประจำเดือน / ปี"
            Height          =   195
            Left            =   120
            TabIndex        =   7
            Top             =   1125
            Width           =   1935
         End
         Begin VB.Label lblAccount 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อสมุดบัญชี"
            Height          =   195
            Left            =   1215
            TabIndex        =   6
            Top             =   765
            Width           =   840
         End
         Begin VB.Label lblOrg 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1365
            TabIndex        =   5
            Top             =   405
            Width           =   690
         End
         Begin VB.Label lblStartYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "/"
            Height          =   195
            Left            =   3610
            TabIndex        =   4
            Top             =   1125
            Width           =   75
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3510
         Left            =   240
         TabIndex        =   11
         Top             =   2145
         Width           =   10410
         _ExtentX        =   18362
         _ExtentY        =   6191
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
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS511s.frx":0000
         FormatStyle(2)  =   "frmACCS511s.frx":015C
         FormatStyle(3)  =   "frmACCS511s.frx":020C
         FormatStyle(4)  =   "frmACCS511s.frx":02C0
         FormatStyle(5)  =   "frmACCS511s.frx":0398
         FormatStyle(6)  =   "frmACCS511s.frx":0450
         FormatStyle(7)  =   "frmACCS511s.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS511s.frx":0550
      End
   End
End
Attribute VB_Name = "frmACCS511s"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS511s"
Private Const SCREEN_ID = "ACCS511s"
Private Const TITLE_NAME = "ข้อมูลยอดคงเหลือของบัญชีเงินฝาก"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mLock As clsLockUI
Private mCArrayCbo As CgrdArray

Private m_BB_REMAIN_ID As String
Private m_BOOK_BANK_ID As String

Private mSRH_OPTION As String
Private m_Cancel As Boolean
Private m_OPTION_STATUS As Boolean

Private sOrg_Code As String
Private sORG_NAME As String
Private sORG_ID As String

Private Enum COL2
   BB_REMAIN_ID = 0
   BB_REMAIN_MONTHYEAR
   BB_REMAIN_DATE
   BOOK_BANK_NO
   BOOK_BANK_NAME
   BB_REMAIN_AMT
   BOOK_BANK_ID
   Create_User
   CREATE_DATETIME
   Update_User
   UPDATE_DATETIME
   BB_REMAIN_MONTH
   BB_REMAIN_YEAR
   count
End Enum
Public Property Get SelectCancel() As Boolean
      SelectCancel = m_Cancel
End Property

Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

Public Property Let gSRH_OPTION(val As String)
   mSRH_OPTION = val
End Property

Public Property Get gBB_REMAIN_ID() As String
   gBB_REMAIN_ID = m_BB_REMAIN_ID
End Property

Public Property Get gBOOK_BANK_ID() As String
   gBOOK_BANK_ID = m_BOOK_BANK_ID
End Property

Public Property Get gORG_ID() As Long
   gORG_ID = sORG_ID
End Property

Public Property Get gORG_CODE() As String
   gORG_CODE = sOrg_Code
End Property

Public Property Get gORG_NAME() As String
   gORG_NAME = sORG_NAME
End Property

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   Dim cls As clsOrg
   Set cls = New clsOrg

   If txtDivision_Name.Text = "" And MskOrg.Text <> gConstOrgAddressFormat Then
      If Not GetOrg_Acc(cls, MskOrg) Then
         mLock.UnlockUI
         If MskOrg.Visible And MskOrg.Enabled Then MskOrg.SetFocus
         GoTo BEFORE_EXIT
      Else
         MskOrg.Text = cls.ORG_FULLCODE
         txtDivision_Name.Text = cls.ORG_NAME
         sORG_ID = cls.ORG_ID
      End If
   End If
   
   If Not Validate_Org(MskOrg, True, lblOrg.Caption) Then
      mLock.UnlockUI
      If MskOrg.Visible And MskOrg.Enabled Then MskOrg.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboStartMonth.listindex > 0 And Len(Trim$(txtStartYear.Text)) <> 4 Then
      If Trim$(txtStartYear.Text) = "" Then
         MsgBox GetMsg(Missing_Data, "ยอดคงเหลือปี จาก"), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         MsgBox GetMsg(Invalid_Data, "ยอดคงเหลือปี จาก"), vbExclamation, MSG_TITLE_EXCLAMATION
      End If
      mLock.UnlockUI
      If txtStartYear.Visible And txtStartYear.Enabled Then
         txtStartYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If cboStartMonth.listindex < 1 And Trim$(txtStartYear.Text) <> "" Then
      MsgBox GetMsg(Missing_Data, "ยอดคงเหลือเดือน จาก"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboStartMonth.Visible And cboStartMonth.Enabled Then
         cboStartMonth.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboEndMonth.listindex > 0 And Len(Trim$(txtEndYear.Text)) <> 4 Then
      If Trim$(txtEndYear.Text) = "" Then
         MsgBox GetMsg(Missing_Data, "ยอดคงเหลือปี ถึง"), vbExclamation, MSG_TITLE_EXCLAMATION
      Else
         MsgBox GetMsg(Invalid_Data, "ยอดคงเหลือปี ถึง"), vbExclamation, MSG_TITLE_EXCLAMATION
      End If
      mLock.UnlockUI
      If txtEndYear.Visible And txtEndYear.Enabled Then
         txtEndYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
      
   If cboEndMonth.listindex < 1 And Trim$(txtEndYear.Text) <> "" Then
      MsgBox GetMsg(Missing_Data, "ยอดคงเหลือเดือน ถึง"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboEndMonth.Visible And cboStartMonth.Enabled Then
         cboEndMonth.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboStartMonth.listindex < 1 And txtStartYear.Text = "" And cboEndMonth.listindex > 0 And txtEndYear.Text <> "" Then
      MsgBox GetMsg(Missing_Data, "เดือน/ปี จาก"), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If cboStartMonth.Visible And cboStartMonth.Enabled Then
         cboStartMonth.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If cboEndMonth.listindex < 1 And Trim$(txtEndYear.Text) = "" Then
      cboEndMonth.listindex = cboStartMonth.listindex
      txtEndYear.Text = txtStartYear.Text
   End If

      
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Sub ClearField()
On Error GoTo ErrHandle

Dim obj As control

   For Each obj In Me
      If TypeOf obj Is SmartTextBox And obj.name <> "txtDivision_Name" Then
         obj.Text = ""
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
   Next obj

   If gUser.ORG_CENTER = "Y" Then
      MskOrg.Text = gConstOrgFormat
      txtDivision_Name.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function AddCboData() As Boolean
On Error GoTo ErrHandle

      
   AddCboData = False
   mCArrayCbo.Clear
   cboAccount.Clear
   Call LoadCboBookBank(cboAccount, mCArrayCbo, mSRH_OPTION, sORG_ID, , , "Y")
   
   '=========== Add month ===========
   cboStartMonth.Clear
   Call LoadComboMonth(cboStartMonth)
   Call cboStartMonth.AddItem("", 0)
   
   cboEndMonth.Clear
   Call LoadComboMonth(cboEndMonth)
   Call cboEndMonth.AddItem("", 0)
   AddCboData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddCboData")
   Err.Raise gErrhandler.LastErrNo, "AddCboData", gErrhandler.LastErrMsg
End Function

Private Sub SetTabindex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   MskOrg.TabIndex = Index
   Index = Index + 1
   cmdDivision.TabIndex = Index
   Index = Index + 1
   cboAccount.TabIndex = Index
   Index = Index + 1
   cboStartMonth.TabIndex = Index
   Index = Index + 1
   txtStartYear.TabIndex = Index
   Index = Index + 1
   cboEndMonth.TabIndex = Index
   Index = Index + 1
   txtEndYear.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   cmdSelect.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   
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
   Dim rowCount As Long
   Dim i As Long
   Dim cls As clsPipeData
   Dim pData(COL2.count) As String
   Dim sBookBankID As String
   Dim sMonthFrom As String
   Dim sMonthTo As String
   Dim sYearFrom As String
   Dim sYearTo As String
      
   LoadData = False
   
   mCArray.Clear
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
      
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   
   If cboAccount.Text <> "" Then
      sBookBankID = mCArrayCbo.data(cboAccount.listindex + 1, COL_BOOK_BANK.BOOK_BANK_ID)
      If Not SASDAddVar(gSaSc, pSASD, "BOOK_BANK_ID", sBookBankID) Then GoTo BEFORE_EXIT
   End If
   
   If cboStartMonth.Text <> "" Then
      Call GetIndexOfCboMonth(cboStartMonth, sMonthFrom)
      sMonthFrom = Format$(val(sMonthFrom), "00")
      If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_MONTH_FROM", sMonthFrom) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtStartYear.Text) <> "" Then
      sYearFrom = Trim$(txtStartYear.Text)
      If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_YEAR_FROM", sYearFrom) Then GoTo BEFORE_EXIT
   End If
   
   If cboEndMonth.Text <> "" Then
      Call GetIndexOfCboMonth(cboEndMonth, sMonthTo)
      sMonthTo = Format$(val(sMonthTo), "00")
      If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_MONTH_TO", sMonthTo) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtEndYear.Text) <> "" Then
      sYearTo = Trim$(txtEndYear.Text)
      If Not SASDAddVar(gSaSc, pSASD, "BB_REMAIN_YEAR_TO", sYearTo) Then GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, pSASD, "OPTION_TYPE", mSRH_OPTION) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A5_LstBookBankRemain", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, rowCount, COL2.count, rcode)
   Call cls.SetValue(COL2.BB_REMAIN_ID, "BB_REMAIN_ID")
   Call cls.SetValue(COL2.BB_REMAIN_MONTH, "BB_REMAIN_MONTH")
   Call cls.SetValue(COL2.BB_REMAIN_YEAR, "BB_REMAIN_YEAR")
   Call cls.SetValue(COL2.BB_REMAIN_DATE, "BB_REMAIN_DATE")
   Call cls.SetValue(COL2.BOOK_BANK_NO, "BOOK_BANK_NO")
   Call cls.SetValue(COL2.BOOK_BANK_NAME, "BOOK_BANK_NAME")
   Call cls.SetValue(COL2.BOOK_BANK_ID, "BOOK_BANK_ID")
   Call cls.SetValue(COL2.BB_REMAIN_AMT, "BB_REMAIN_AMT")
   Call cls.SetValue(COL2.Create_User, "CREATE_USER")
   Call cls.SetValue(COL2.CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(COL2.Update_User, "UPDATE_USER")
   Call cls.SetValue(COL2.UPDATE_DATETIME, "UPDATE_DATETIME")
   
   For i = 0 To rowCount - 1
      pData(COL2.BB_REMAIN_ID) = cls.GetValue(COL2.BB_REMAIN_ID)
      pData(COL2.BB_REMAIN_MONTH) = cls.GetValue(COL2.BB_REMAIN_MONTH)
      
      Select Case pData(COL2.BB_REMAIN_MONTH)
         Case "01"
            pData(COL2.BB_REMAIN_MONTH) = "มกราคม"
         Case "02"
            pData(COL2.BB_REMAIN_MONTH) = "กุมภาพันธ์"
         Case "03"
            pData(COL2.BB_REMAIN_MONTH) = "มีนาคม"
         Case "04"
            pData(COL2.BB_REMAIN_MONTH) = "เมษายน"
         Case "05"
            pData(COL2.BB_REMAIN_MONTH) = "พฤษภาคม"
         Case "06"
            pData(COL2.BB_REMAIN_MONTH) = "มิถุนายน"
         Case "07"
            pData(COL2.BB_REMAIN_MONTH) = "กรกฎาคม"
         Case "08"
            pData(COL2.BB_REMAIN_MONTH) = "สิงหาคม"
         Case "09"
            pData(COL2.BB_REMAIN_MONTH) = "กันยายน"
         Case "10"
            pData(COL2.BB_REMAIN_MONTH) = "ตุลาคม"
         Case "11"
            pData(COL2.BB_REMAIN_MONTH) = "พฤศจิกายน"
         Case "12"
            pData(COL2.BB_REMAIN_MONTH) = "ธันวาคม"
      End Select
      
      pData(COL2.BB_REMAIN_YEAR) = cls.GetValue(COL2.BB_REMAIN_YEAR)
      pData(COL2.BB_REMAIN_DATE) = modDate.ThaiDate(cls.GetValue(COL2.BB_REMAIN_DATE))
      pData(COL2.BOOK_BANK_NO) = Format_BookBankNo(cls.GetValue(COL2.BOOK_BANK_NO))
      pData(COL2.BOOK_BANK_NAME) = cls.GetValue(COL2.BOOK_BANK_NAME)
      pData(COL2.BOOK_BANK_ID) = cls.GetValue(COL2.BOOK_BANK_ID)
      pData(COL2.BB_REMAIN_AMT) = Format_Number(cls.GetValue(COL2.BB_REMAIN_AMT))
      pData(COL2.Create_User) = cls.GetValue(COL2.Create_User)
      pData(COL2.CREATE_DATETIME) = modDate.UserDate(cls.GetValue(COL2.CREATE_DATETIME))
      pData(COL2.Update_User) = cls.GetValue(COL2.Update_User)
      pData(COL2.UPDATE_DATETIME) = modDate.UserDate(cls.GetValue(COL2.UPDATE_DATETIME))
      
      pData(COL2.BB_REMAIN_MONTHYEAR) = pData(COL2.BB_REMAIN_MONTH) & " " & pData(COL2.BB_REMAIN_YEAR)
      
      mCArray.Add pData
   Next i
   
   mCGridEX.Rebind
   LoadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสอ้างอิงยอดคงเหลือบัญชีเงินฝาก", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือประจำเดือน / ปี", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ ณ วันที่", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชีธนาคาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อบัญฃีธนาคาร", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยอดคงเหลือ", 3, jgexAlignRight)
   
   m_TotalWidth = 18
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.init(COL2.count)
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cboAccount_Click()
On Error GoTo ErrHandle

   If grdData.row > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboEndMonth_Click()
On Error GoTo ErrHandle
   
   If grdData.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboEndMonth_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cboStartMonth_Change()
On Error GoTo ErrHandle

   If grdData.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStartMonth_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   If grdData.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdSelect.Enabled = False
   If MskOrg.Visible And MskOrg.Enabled Then
      MskOrg.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDivision_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg

   Set cls = New clsOrg
   Call OnCmdOrgClick(MskOrg, txtDivision_Name, cls)
   sORG_ID = cls.ORG_ID
   
   mCArrayCbo.Clear
   cboAccount.Clear
   Call LoadCboBookBank(cboAccount, mCArrayCbo, mSRH_OPTION, sORG_ID)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDivision_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If grdData.row > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not LoadData Then
      cmdSelect.Enabled = False
      GoTo BEFORE_EXIT
   End If
   
   cmdSelect.Enabled = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle

   If grdData.row < 1 Then GoTo BEFORE_EXIT

   m_BB_REMAIN_ID = mCArray.data(grdData.row, COL2.BB_REMAIN_ID)
   m_BOOK_BANK_ID = mCArray.data(grdData.row, COL2.BOOK_BANK_ID)
   sOrg_Code = MskOrg.Text
   sORG_NAME = txtDivision_Name.Text
   m_Cancel = False
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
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
   Call InitForm_Style(Me, True, True, True)
   
   Set mCArrayCbo = New CgrdArray
   If gUser.ORG_CENTER = "Y" Then
      MskOrg.Enabled = True
      cmdDivision.Enabled = True
   Else
      MskOrg.Enabled = False
      cmdDivision.Enabled = False
   End If
   Call initGrid
   Call CenterForm(Me)
   
   MskOrg.Text = Format_Org(gUser.ORG_FULLCODE)
   txtDivision_Name.Text = gUser.ORG_NAME
   sORG_ID = gUser.ORG_ID
   sOrg_Code = MskOrg.Text
   sORG_NAME = txtDivision_Name.Text

   Call AddCboData
   Call SetTabindex
   
   m_Cancel = True
   cboAccount.listindex = -1
   cboStartMonth.listindex = -1
   cboEndMonth.listindex = -1
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   cmdSelect.Enabled = False
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set mCArrayCbo = Nothing
   Set frmACCS511s = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
   On Error GoTo ErrHandle
   
   If grdData.row < 1 Then GoTo BEFORE_EXIT
   
   m_BB_REMAIN_ID = mCArray.data(grdData.row, COL2.BB_REMAIN_ID)
   m_BOOK_BANK_ID = mCArray.data(grdData.row, COL2.BOOK_BANK_ID)
   sOrg_Code = MskOrg.Text
   sORG_NAME = txtDivision_Name.Text
   m_Cancel = False
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change()
On Error GoTo ErrHandle

   txtDivision_Name.Text = ""
   If cboAccount.ListCount > 0 Then
      cboAccount.listindex = 0
   End If
   If cboStartMonth.ListCount > 0 Then
      cboStartMonth.listindex = -1
   End If
   If cboEndMonth.ListCount > 0 Then
      cboEndMonth.listindex = -1
   End If
   txtStartYear.Text = ""
   txtEndYear.Text = ""
   cboAccount.Clear
   If grdData.row > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdSelect.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_GotFocus()
   Call SetHighLightMaskEdBox(MskOrg)
End Sub

Private Sub mskOrg_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   Dim cls As clsOrg
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set cls = New clsOrg

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, MskOrg) Then
      mLock.UnlockUI
      If MskOrg.Visible And MskOrg.Enabled Then MskOrg.SetFocus
      GoTo BEFORE_EXIT
   Else
      MskOrg.Text = cls.ORG_FULLCODE
      txtDivision_Name.Text = cls.ORG_NAME
      sORG_ID = cls.ORG_ID
   End If
   
   mCArrayCbo.Clear
   cboAccount.Clear
   Call LoadCboBookBank(cboAccount, mCArrayCbo, mSRH_OPTION, sORG_ID)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEndYear_Change()
On Error GoTo ErrHandle

   If grdData.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEndYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEndYear_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEndYear)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEndYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtStartYear_Change()
On Error GoTo ErrHandle

   If grdData.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtStartYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtStartYear_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtStartYear)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtStartYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
