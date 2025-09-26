VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS207 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7455
   ClientLeft      =   120
   ClientTop       =   1995
   ClientWidth     =   11805
   LinkTopic       =   "Form1"
   ScaleHeight     =   7455
   ScaleWidth      =   11805
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10290
      TabIndex        =   12
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   120
      TabIndex        =   11
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1500
      TabIndex        =   10
      Top             =   6690
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2880
      TabIndex        =   9
      Top             =   6690
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6645
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   11505
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดการกำหนดเอง"
         Height          =   1665
         Left            =   1530
         TabIndex        =   17
         Top             =   1830
         Width           =   8055
         Begin EMS.SmartTextBox txtRemark 
            Height          =   705
            Left            =   2520
            TabIndex        =   20
            Top             =   810
            Width           =   5370
            _ExtentX        =   9472
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   250
            MultiLine       =   -1  'True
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
         Begin EMS.SmartTextBox txtTarget 
            Height          =   315
            Left            =   2520
            TabIndex        =   21
            Top             =   390
            Width           =   855
            _ExtentX        =   1508
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   1
            MaxValue        =   2643
            MaxLength       =   4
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
         Begin VB.Label lblTarget 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "เป้าหมายเช่า/ใช้ เครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   225
            TabIndex        =   19
            Top             =   450
            Width           =   2130
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หมายเหตุ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1680
            TabIndex        =   18
            Top             =   870
            Width           =   675
         End
      End
      Begin VB.OptionButton optManual 
         BackColor       =   &H00FFFFFF&
         Caption         =   "กำหนดเอง"
         Height          =   195
         Left            =   1800
         TabIndex        =   16
         Top             =   1380
         Value           =   -1  'True
         Width           =   1245
      End
      Begin VB.OptionButton optAuto 
         BackColor       =   &H00FFFFFF&
         Caption         =   "คำนวณจากเวลามาตรฐาน / ชั่วโมงขั้นต่ำ"
         Height          =   195
         Left            =   3030
         TabIndex        =   15
         Top             =   1380
         Width           =   4425
      End
      Begin EMS.SmartTextBox txtCreateUser 
         Height          =   315
         Left            =   660
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   6210
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         BackColor       =   14737632
         BorderWidth     =   0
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
      Begin EMS.SmartTextBox txtCreateDate 
         Height          =   315
         Left            =   3360
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   6210
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         BackColor       =   14737632
         BorderWidth     =   0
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
         Left            =   6240
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   6210
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   556
         BackColor       =   14737632
         BorderWidth     =   0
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
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   9300
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   6210
         Width           =   2025
         _ExtentX        =   3572
         _ExtentY        =   556
         BackColor       =   14737632
         BorderWidth     =   0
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2700
         TabIndex        =   13
         Top             =   870
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   2643
         MaxLength       =   4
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
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         Caption         =   "รายละเอียดการคำนวณ"
         Height          =   3345
         Left            =   1530
         TabIndex        =   22
         Top             =   1830
         Width           =   8565
         Begin GridEX20.GridEX grdData 
            Height          =   2865
            Left            =   150
            TabIndex        =   23
            Top             =   270
            Width           =   8235
            _ExtentX        =   14526
            _ExtentY        =   5054
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            PreviewRowLines =   3
            HeaderStyle     =   2
            MethodHoldFields=   -1  'True
            GroupByBoxVisible=   0   'False
            RowHeaders      =   -1  'True
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            FormatStylesCount=   7
            FormatStyle(1)  =   "frmEMSS207.frx":0000
            FormatStyle(2)  =   "frmEMSS207.frx":015C
            FormatStyle(3)  =   "frmEMSS207.frx":020C
            FormatStyle(4)  =   "frmEMSS207.frx":02C0
            FormatStyle(5)  =   "frmEMSS207.frx":0398
            FormatStyle(6)  =   "frmEMSS207.frx":0450
            FormatStyle(7)  =   "frmEMSS207.frx":0530
            ImageCount      =   0
            PrinterProperties=   "frmEMSS207.frx":0550
         End
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1710
         TabIndex        =   14
         Top             =   900
         Width           =   870
      End
      Begin VB.Label Label6 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   255
         Left            =   5520
         TabIndex        =   8
         Top             =   6255
         Width           =   735
      End
      Begin VB.Label Label5 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   255
         Left            =   8340
         TabIndex        =   7
         Top             =   6255
         Width           =   915
      End
      Begin VB.Label Label4 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   255
         Left            =   2700
         TabIndex        =   6
         Top             =   6255
         Width           =   855
      End
      Begin VB.Label Label2 
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   6255
         Width           =   555
      End
   End
End
Attribute VB_Name = "frmEMSS207"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS207"
Private Const SCREEN_ID = "EMSS207"
Private Const TITLE_NAME = "ข้อมูลเป้าหมายเช่า/ใช้ เครื่องจักรกล"
   
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mSCREEN_NO As String

Private Enum COL
   C_SEQ
   C_TYPE
   C_GROUP
   C_TARGET
   C_COUNT
End Enum



Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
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
   
   mSCREEN_NO = SCREEN_ID
   Me.tag = mSCREEN_NO
   
   Call InitForm_Style(Me, True, True)

   Call initGrid
   
      txtCreateUser.Text = "SIRIC_AR"
   txtUpdateUser.Text = "SIRIC_AR"
   txtCreateDate.Text = "     17/10/2554 12:49:03"
   txtUpdateDate.Text = "     17/10/2554 12:49:03"


  Frame3.Visible = False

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

Private Sub initGrid()
   On Error GoTo ErrHandle
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเครื่องจักรกล", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มเครื่องจักรกล", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เป้าหมายเช่า/ใช้", 3, jgexAlignCenter)

     
   m_TotalWidth = 16
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub optManual_Click()
On Error GoTo ErrHandle
If optManual.value Then
   Frame3.Visible = False
   Frame2.Visible = True
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optManual_Click")
   Err.Raise gErrhandler.LastErrNo, "optManual_Click", gErrhandler.LastErrMsg
End Sub

Private Sub optAuto_Click()
On Error GoTo ErrHandle
   Call LoadData
If optAuto.value Then
   Frame2.Visible = False
   Frame3.Visible = True
End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "optAuto_Click")
   Err.Raise gErrhandler.LastErrNo, "optAuto_Click", gErrhandler.LastErrMsg
End Sub

Private Function LoadData()
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim Rowcount As Long
Dim i As Long
Dim pData(COL.C_COUNT) As String
   LoadData = False
   
   mCArray.Clear
   
   
    pData(COL.C_SEQ) = 1
    pData(COL.C_TYPE) = "04 : เครื่องตัดหญ้า"
    pData(COL.C_GROUP) = "01 : เครื่องตัดหญ้าแบบคนเข็น"
    pData(COL.C_TARGET) = 165
    mCArray.Add pData
    
    pData(COL.C_SEQ) = 2
    pData(COL.C_TYPE) = "04 : เครื่องตัดหญ้า"
    pData(COL.C_GROUP) = "02 : เครื่องตัดหญ้าแบบสะพาย"
    pData(COL.C_TARGET) = 170
    mCArray.Add pData
    
    pData(COL.C_SEQ) = 3
    pData(COL.C_TYPE) = "04 : เครื่องตัดหญ้า"
    pData(COL.C_GROUP) = "03 : รถตัดหญ้าแบบนั่งขับ"
    pData(COL.C_TARGET) = 176
    mCArray.Add pData
    
    pData(COL.C_SEQ) = 4
    pData(COL.C_TYPE) = "04 : เครื่องตัดหญ้า"
    pData(COL.C_GROUP) = "04 : เครื่องตัดหญ้าแบบติดฟาร์มแทรคเตอร์"
    pData(COL.C_TARGET) = 150
   mCArray.Add pData

    pData(COL.C_SEQ) = 5
    pData(COL.C_TYPE) = "04 : เครื่องตัดหญ้า"
    pData(COL.C_GROUP) = "05 : เครื่องตัดหญ้าแบบข้ออ่อน(สะพาย)"
    pData(COL.C_TARGET) = 185
     mCArray.Add pData

    pData(COL.C_SEQ) = 6
    pData(COL.C_TYPE) = "05 : เครื่องสูบน้ำ/ปั้มน้ำ"
    pData(COL.C_GROUP) = "01 : เครื่องสูบน้ำ(ดีเซล)ขนาด 3 นิ้ว"
    pData(COL.C_TARGET) = 170
     mCArray.Add pData

   pData(COL.C_SEQ) = 7
    pData(COL.C_TYPE) = "05 : เครื่องสูบน้ำ/ปั้มน้ำ"
    pData(COL.C_GROUP) = "02 : เครื่องสูบน้ำ(ดีเซล)ขนาด 4 นิ้ว"
    pData(COL.C_TARGET) = 176
     mCArray.Add pData

   pData(COL.C_SEQ) = 8
    pData(COL.C_TYPE) = "05 : เครื่องสูบน้ำ/ปั้มน้ำ"
    pData(COL.C_GROUP) = "03 : เครื่องสูบน้ำ(ดีเซล)ขนาด 6 นิ้ว"
    pData(COL.C_TARGET) = 150
     mCArray.Add pData
    
   pData(COL.C_SEQ) = 9
    pData(COL.C_TYPE) = "05 : เครื่องสูบน้ำ/ปั้มน้ำ"
    pData(COL.C_GROUP) = "04 : เครื่องสูบน้ำ(เบนซิน)"
    pData(COL.C_TARGET) = 185
     mCArray.Add pData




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
