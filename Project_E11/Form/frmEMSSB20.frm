VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSSB20 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7485
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11880
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7485
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   0
      TabIndex        =   12
      Top             =   -90
      Width           =   11655
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1110
         Left            =   90
         TabIndex        =   17
         Top             =   135
         Width           =   11490
         Begin EMS.SmartTextBox txtOrderDetail 
            Height          =   315
            Left            =   1680
            TabIndex        =   20
            Top             =   240
            Width           =   7815
            _ExtentX        =   13785
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   14
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   13
            Top             =   0
            Width           =   0
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9930
            TabIndex        =   5
            Top             =   600
            Width           =   1395
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9930
            TabIndex        =   4
            Top             =   135
            Width           =   1395
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   2760
            Style           =   1  'Graphical
            TabIndex        =   1
            Top             =   615
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   5145
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   615
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   1680
            TabIndex        =   0
            Top             =   615
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   4080
            TabIndex        =   2
            Top             =   615
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "รายการสิ่งของ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   645
            TabIndex        =   19
            Top             =   300
            Width           =   960
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ตั้งแต่วันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   4
            Left            =   855
            TabIndex        =   16
            Top             =   675
            Width           =   720
         End
         Begin VB.Label lblData 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   5
            Left            =   3750
            TabIndex        =   15
            Top             =   675
            Width           =   180
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   5145
         Left            =   90
         TabIndex        =   6
         Top             =   1290
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   9075
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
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
         FormatStyle(1)  =   "frmEMSSB20.frx":0000
         FormatStyle(2)  =   "frmEMSSB20.frx":015C
         FormatStyle(3)  =   "frmEMSSB20.frx":020C
         FormatStyle(4)  =   "frmEMSSB20.frx":02C0
         FormatStyle(5)  =   "frmEMSSB20.frx":0398
         FormatStyle(6)  =   "frmEMSSB20.frx":0450
         FormatStyle(7)  =   "frmEMSSB20.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB20.frx":0550
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10035
      TabIndex        =   11
      Top             =   6600
      Width           =   1395
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   6600
      Width           =   1395
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1590
      TabIndex        =   18
      Top             =   6510
      Width           =   7145
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H80000005&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   8
         Top             =   180
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   6620
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1270
         TabIndex        =   9
         Top             =   180
         Width           =   5305
         _ExtentX        =   9366
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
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
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8810
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11880
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSSB20"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private mLock As clsLockUI
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mClsReport As clsReport
Dim clsPrt As clsPrintGrid

Private Const FilterPic = "CSV(*.csv)|*.csv|Text (*.txt)|*.txt"
Private mErrCode As Long

Private Const MODULE_NAME = "frmEMSSB20"
Private Const TITLE_NAME = "สืบค้นราคา"
Private Const SCREEN_ID = "EMSSB20"
Private mSCREEN_NO As String
Private partTypeDesc As String

Private Enum COL
   C_ORDER_DETAIL
   C_LAST_PRICE
   C_LAST_PRICE_DATE
   C_F109_NO
   C_F128_NO
   C_UNIT_NAME
   C_SUPPLIER_NAME
   C_COUNT
End Enum

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & mSCREEN_NO & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearCondition
   Call ClearGrid
   
   If txtOrderDetail.Visible And txtOrderDetail.Enabled Then
      txtOrderDetail.SetFocus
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


Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSSB20 = Nothing

   Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   
   Dim sCondition As String
   Dim sConditionFix As String
   
   Load frmPreview

   Set clsPrt.VSPrinter = frmPreview.mSVSP
   Set clsPrt.initGrid = mGridEX
   clsPrt.set_SCREEN_ID = mSCREEN_NO
   clsPrt.set_TITLE_NAME = TITLE_NAME & partTypeDesc
   clsPrt.SET_ORIENTATION = orLandscape
   
   clsPrt.ColumnFormat = "7|4|4|5|5|3|7"
   clsPrt.ColumnAdjust = "0.9|0|0|0.9|0.9|0|0.9"

   sConditionFix = "เงื่อนไข: "

   If txtOrderDetail.Text <> "" Then sCondition = sCondition & sConditionFix & "รายการสิ่งของ: " & txtOrderDetail.Text

   If mskDate(0).Text <> gConstMskDate Then
      If sCondition = "" Then
        sCondition = sCondition & sConditionFix
      Else
        sCondition = sCondition & ", "
     End If
     
        If mskDate(0).Text <> mskDate(1).Text Then
           sCondition = sCondition & "ตั้งแต่วันที่ : " & mskDate(0).Text
           sCondition = sCondition & " ถึง " & mskDate(1).Text
        Else
            sCondition = sCondition & "วันที่ : " & mskDate(0).Text
        End If
        
   End If
    
   If sCondition = "" Then sCondition = sCondition & sConditionFix
   clsPrt.set_CONDITION = sCondition
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not clsPrt.Previews(mErrCode) Then GoTo BEFORE_EXIT
    
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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
   
   If Not Validate Then
        mLock.UnlockUI
        GoTo BEFORE_EXIT
   End If
   
    If Not LoadData Then
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If
   
   mLock.UnlockUI
   cmdPrint.Enabled = True
   Frame3.Enabled = True
   chkToFile.Enabled = True
   
   If grdData.Visible And grdData.Enabled Then
      grdData.SetFocus
   End If
   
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

Private Function Validate() As Boolean
On Error GoTo ErrHandle
   Dim eERR As Enum_ErrorType
   Validate = False
   
     '==== วันที่ ===='
    
    If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "ตั้งแต่วันที่", "ถึง", False, False, False, eERR) Then
         mLock.UnlockUI
       If eERR = ERR_TYPE_FROM Then
          If mskDate(0).Visible And mskDate(0).Enabled Then
             mskDate(0).SetFocus
          End If
       Else
          If mskDate(1).Visible And mskDate(1).Enabled Then
             mskDate(1).SetFocus
          End If
       End If
       GoTo BEFORE_EXIT
    End If
    
    
   
   Validate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim pdata(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sOrderDetail As String
   Dim sDateFr As String
   Dim sDateTo As String
   
   LoadData = False

   sOrderDetail = txtOrderDetail.Text
   sDateFr = DateDMY2YMD(mskDate(0).Text)
   sDateTo = DateDMY2YMD(mskDate(1).Text)
   
   mArray.Clear
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORDER_DETAIL", sOrderDetail) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATE_FR", sDateFr) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DATE_TO", sDateTo) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "E11_SrhLastPrice", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = gSaSc.SASDGetValue(rcode, "RECORD_COUNT")

   Set cls = New clsPipeData
   If Not cls.init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If
   
      Call cls.SetValue(COL.C_ORDER_DETAIL, "ORDER_DETAIL")
      Call cls.SetValue(COL.C_LAST_PRICE, "LAST_PRICE")
      Call cls.SetValue(COL.C_LAST_PRICE_DATE, "LAST_PRICE_DATE")
      Call cls.SetValue(COL.C_F109_NO, "F109_NO")
      Call cls.SetValue(COL.C_F128_NO, "F128_NO")
      Call cls.SetValue(COL.C_UNIT_NAME, "UNIT_NAME")
      Call cls.SetValue(COL.C_SUPPLIER_NAME, "SUPPLIER_NAME")

   For i = 0 To rowCount - 1
      pdata(COL.C_ORDER_DETAIL) = cls.GetValue(COL.C_ORDER_DETAIL)
      pdata(COL.C_LAST_PRICE) = Format_Money(cls.GetValue(COL.C_LAST_PRICE))
      pdata(COL.C_LAST_PRICE_DATE) = ThaiDate(cls.GetValue(COL.C_LAST_PRICE_DATE))
      pdata(COL.C_F109_NO) = cls.GetValue(COL.C_F109_NO)
      pdata(COL.C_F128_NO) = cls.GetValue(COL.C_F128_NO)
      pdata(COL.C_UNIT_NAME) = cls.GetValue(COL.C_UNIT_NAME)
      pdata(COL.C_SUPPLIER_NAME) = cls.GetValue(COL.C_SUPPLIER_NAME)
      

      mArray.Add (pdata)
   Next i
  
   LoadData = True

BEFORE_EXIT:
   mGridEX.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Sub cmdToFile_Click()
On Error GoTo ErrHandle

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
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

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = TITLE_NAME & partTypeDesc
   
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

   Dim i As Integer
   
   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO
   
   Select Case gCurrAppPartType
   
      Case gAppType.App_Part_Type_P
         partTypeDesc = "ซื้อครั้งหลังสุด"
      Case gAppType.App_Part_Type_E
         partTypeDesc = "ซื้อครั้งหลังสุด"
      Case gAppType.App_Part_Type_S
         partTypeDesc = "จ้างครั้งหลังสุด"
      Case Else
      
   End Select
 
   Call initGrid
   Call SetProperty
   Call SetTabIndex
   
   Call InitForm_Style(Me, True, True, True)
   
   Me.Caption = TITLE_NAME & partTypeDesc & Space(1) & "[" & mSCREEN_NO & "]"
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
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
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Set clsPrt = New clsPrintGrid

   Call Grid_Init_Default(grdData, True, True, True)
   
   Dim strColLastPrice As String
   Dim strColLastPriceDate As String
   Dim strColSupplierName As String
   Dim strColOrder As String
   
   Select Case gCurrAppPartType
   
       Case gAppType.App_Part_Type_S
            strColLastPrice = "ราคาจ้างครั้งหลังสุด"
            strColLastPriceDate = "วันที่จ้างครั้งหลังสุด"
            strColSupplierName = "จากผู้รับจ้าง"
            strColOrder = "รายละเอียดการจ้าง"
       Case Else
            strColLastPrice = "ราคาซื้อครั้งหลังสุด"
            strColLastPriceDate = "วันที่ซื้อครั้งหลังสุด"
            strColSupplierName = "ซื้อจากผู้ขาย"
            strColOrder = "รายการสิ่งของ"
   End Select


   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, strColOrder, 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, strColLastPrice, 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, strColLastPriceDate, 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญา", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ. 1-28", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยนับ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, strColSupplierName, 6, jgexAlignLeft)
   m_TotalWidth = 30

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 100)

   Call mArray.init(COL.C_COUNT)
   Call mGridEX.InitObject(grdData, mArray, , True)


   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub ClearGrid()
On Error GoTo ErrHandle

   If grdData.rowCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
   End If

   cmdPrint.Enabled = False
   chkToFile.value = vbUnchecked
   txtToFile.Text = ""
   chkToFile.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub
Private Sub ClearCondition()
On Error GoTo ErrHandle
   Dim i As Integer
   
   txtOrderDetail.Text = ""
   txtOrderDetail.SetFocus
   
   For i = 0 To mskDate.count - 1
      mskDate(i).Text = gConstMskDate
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   Dim i As Integer
   txtOrderDetail.Enabled = True
   txtOrderDetail.TabStop = True
   txtOrderDetail.alignMent = vbLeftJustify
   txtOrderDetail.maxLength = 250
   
   
   For i = 0 To mskDate.count - 1
        mskDate(i).Mask = gConstMskDateFormat
        mskDate(i).Enabled = True
        mskDate(i).TabStop = True
        cmdDate(i).TabStop = True
   Next i
  
   cmdSearch.TabStop = True
   cmdClear.TabStop = True
   grdData.TabStop = True
   cmdPrint.TabStop = True
   chkToFile.TabStop = True
   txtToFile.TabStop = False
   cmdToFile.TabStop = True
   cmdExit.TabStop = True
   
   If gCurrAppPartType = gAppType.App_Part_Type_S Then
      lblData(0).Caption = "รายละเอียดการจ้าง"
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   Err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtOrderDetail.tabIndex = Index
   Index = Index + 1
   
   mskDate(0).tabIndex = Index
   Index = Index + 1
   cmdDate(0).tabIndex = Index
   Index = Index + 1
   mskDate(1).tabIndex = Index
   Index = Index + 1
   cmdDate(1).tabIndex = Index
   Index = Index + 1
   
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdClear.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdPrint.tabIndex = Index
   Index = Index + 1
   chkToFile.tabIndex = Index
   Index = Index + 1
   txtToFile.tabIndex = Index
   Index = Index + 1
   cmdToFile.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
    Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtOrderDetail_Change()
On Error GoTo ErrHandle

   Call ClearGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrderDetail_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtOrderDetail_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtOrderDetail)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtOrderDetail_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
