VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS163 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7380
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15120
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7380
   ScaleWidth      =   15120
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10505
      TabIndex        =   5
      Top             =   6600
      Width           =   1210
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   -30
      TabIndex        =   4
      Top             =   6600
      Width           =   1210
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8520
      Top             =   6555
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6555
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1725
         Left            =   90
         TabIndex        =   7
         Top             =   150
         Width           =   11535
         Begin VB.CheckBox chkOption 
            BackColor       =   &H00FFFFFF&
            Caption         =   "แสดงเฉพาะหน่วยงานที่มีการจัดสรรเงินงบประมาณ"
            Height          =   345
            Left            =   3000
            TabIndex        =   20
            Top             =   445
            Width           =   3825
         End
         Begin EMS.SmartTextBox txtYearAccs163 
            Height          =   315
            Left            =   1830
            TabIndex        =   19
            Top             =   460
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
            InputStyle      =   1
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
         Begin VB.CommandButton cmdFindOrgName2 
            Caption         =   "..."
            Height          =   315
            Left            =   2580
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   1200
            Width           =   375
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10020
            TabIndex        =   10
            Top             =   825
            Width           =   1210
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10020
            TabIndex        =   9
            Top             =   390
            Width           =   1210
         End
         Begin VB.CommandButton cmdFindOrgName1 
            Caption         =   "..."
            Height          =   315
            Left            =   2580
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   825
            Width           =   375
         End
         Begin MSMask.MaskEdBox MskOrg2Accs163 
            Height          =   315
            Left            =   1830
            TabIndex        =   12
            Top             =   1200
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrg2Accs163 
            Height          =   315
            Left            =   3000
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   1200
            Width           =   4605
            _ExtentX        =   8123
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtOrgAccs163 
            Height          =   315
            Left            =   3000
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   825
            Width           =   4605
            _ExtentX        =   8123
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin MSMask.MaskEdBox MskOrgAccs163 
            Height          =   315
            Left            =   1830
            TabIndex        =   15
            Top             =   840
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1050
            TabIndex        =   18
            Top             =   900
            Width           =   690
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1545
            TabIndex        =   17
            Top             =   1230
            Width           =   180
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   855
            TabIndex        =   16
            Top             =   520
            Width           =   870
         End
      End
      Begin GridEX20.GridEX grdEX 
         Height          =   4515
         Left            =   90
         TabIndex        =   21
         Top             =   1920
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   7964
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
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
         FormatStyle(1)  =   "frmACCS163.frx":0000
         FormatStyle(2)  =   "frmACCS163.frx":015C
         FormatStyle(3)  =   "frmACCS163.frx":020C
         FormatStyle(4)  =   "frmACCS163.frx":02C0
         FormatStyle(5)  =   "frmACCS163.frx":0398
         FormatStyle(6)  =   "frmACCS163.frx":0450
         ImageCount      =   0
         PrinterProperties=   "frmACCS163.frx":0530
      End
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      Height          =   525
      Left            =   1320
      TabIndex        =   0
      Top             =   6510
      Width           =   7100
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File"
         Height          =   255
         Left            =   90
         TabIndex        =   2
         Top             =   180
         Width           =   1005
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   6570
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1170
         TabIndex        =   3
         Top             =   150
         Width           =   5370
         _ExtentX        =   9472
         _ExtentY        =   556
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
   End
End
Attribute VB_Name = "frmACCS163"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME = "frmACCS163"
Private Const SCREEN_ID = "ACCS163"
Private Const TITLE_NAME = "สืบค้นข้อมูลวงเงินงบประมาณ"
Private CountAct As Long
Private Const FilterPic = "Text (*.txt)|*.txt"
Private mErrCode As Long

Private SCREEN_NO As String
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCArray2 As CgrdArray
Private mCondition As String
Dim blnEOF As Boolean

Dim tmSum As Double
Private iMode As Enum_ScrMode
Dim Colcount As Integer

Private mShowPrintPreview As Boolean


Private Enum COL
   SEQ = 0
    BUDGET_YEAR
   ORG_DESCRIPTION
   TOTAL_AMT
   ORG_ID
   ORG_FULLCODE
   Org_Name

   count
End Enum

Private Enum COL2
   EXP_NAME
   EXP_ID
   count
End Enum

Private Sub Init_Grid()
On Error GoTo ErrHandle

Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Dim sEXPNAME As String
Dim i As Integer


   Call Grid_Init_Default(grdEX, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปีงบประมาณ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงานที่ได้รับจัดสรรเงินงบประมาณ", 12, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินรวม", 5, jgexAlignRight)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Org_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_FULLCODE", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Org_name", 0, jgexAlignCenter, , , False)

   
      For i = 1 To mCArray2.ItemCount
         sEXPNAME = mCArray2(i, COL2.EXP_NAME)
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, sEXPNAME, 3, jgexAlignRight)
      Next i
      
      
   m_TotalWidth = 23
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.count + mCArray2.ItemCount)
   Call mCGridEX.InitObject(grdEX, mCArray, , False)


   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

Dim obj As control

   txtYearAccs163.text = ""
   txtToFile.text = ""
   
   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs163.text = gConstOrgFormat
      MskOrgAccs163.tag = ""
      txtOrgAccs163.text = ""
      MskOrg2Accs163.text = gConstOrgFormat
      MskOrg2Accs163.tag = ""
      txtOrg2Accs163.text = ""
      
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   iMode = Initial
   If grdEX.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(iMode)
   
   mCondition = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Function Validate() As Boolean
On Error GoTo ErrHandle

Validate = False

       If Trim$(txtYearAccs163.text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtYearAccs163.SetFocus
         GoTo BEFORE_EXIT
      End If
      
   If Len(Trim$(txtYearAccs163.text)) <> 0 Then
         If Len(Trim$(txtYearAccs163.text)) <> 4 Then
         mLock.UnlockUI
         Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ 4 หลัก ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         txtYearAccs163.SetFocus
         GoTo BEFORE_EXIT
         End If
   End If
   
   If Not Global_Validate_OrgCode_FromTo(MskOrgAccs163, MskOrg2Accs163, txtOrgAccs163, txtOrg2Accs163, False, True, "หน่วยงาน จาก", "หน่วยงาน ถึง") Then
      mLock.UnlockUI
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
   Dim Rowcount As Long
   Dim pData() As String
   Dim i As Long
   Dim j As Long
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   
   Dim sBUDGET_YEAR As String
   Dim sDATE_FROM As String
   Dim sDATE_TO As String
   Dim sOption As String
   Dim sTOption As String
   
   Dim sOrgFrom As String
   Dim sOrgTo As String
   Dim bFirstDetail As Boolean
   Dim sOldType As String
   Dim sStage As String
   Dim sTotal As Double
   
   LoadData = False

   mCArray.Clear
   
   Call SetPrintCondition
   
   sBUDGET_YEAR = Trim$(txtYearAccs163.text)
   sOrgFrom = Trim$(MskOrgAccs163.tag)
   sOrgTo = Trim$(MskOrg2Accs163.tag)
   
   
     If chkOption.value Then
      sOption = "2"
   Else
      sOption = "1"
   End If
          
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_FR", Unformat_Org(MskOrgAccs163.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE_TO", Unformat_Org(MskOrg2Accs163.text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", sOption) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_SrhCenterBudget", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   Colcount = val(SASDGetValue(gSaSc, rcode, "PAY_TYPE_ROW_COUNT"))
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls2.init(gSaSc, columnpipe, Colcount, COL2.count, rcode)
   Call cls.SetValue(COL.ORG_ID, "ORG_ID")
   Call cls.SetValue(COL.ORG_FULLCODE, "ORG_FULLCODE")
   Call cls.SetValue(COL.Org_Name, "ORG_NAME")
   Call cls.SetValue(COL.TOTAL_AMT, "TOTAL_AMT")
   Call cls2.SetValue(COL2.EXP_ID, "EXP_ID")
   Call cls2.SetValue(COL2.EXP_NAME, "EXP_NAME")
   Call mCArray2.init(COL2.count)
   mCArray2.Clear
   For i = 0 To Colcount - 1
      ReDim pData(COL2.count) As String
      pData(COL2.EXP_ID) = cls2.GetValue(COL2.EXP_ID)
      pData(COL2.EXP_NAME) = cls2.GetValue(COL2.EXP_NAME)
     mCArray2.Add pData
   Next i
   
 Call Init_Grid
   

   For i = 0 To Rowcount - 1
      ReDim pData(COL.count + mCArray2.ItemCount) As String
      pData(COL.SEQ) = i + 1
      pData(COL.ORG_ID) = cls.GetValue(COL.ORG_ID)
      pData(COL.ORG_FULLCODE) = cls.GetValue(COL.ORG_FULLCODE)
      pData(COL.Org_Name) = cls.GetValue(COL.Org_Name)
      pData(COL.BUDGET_YEAR) = sBUDGET_YEAR
      pData(COL.TOTAL_AMT) = Format_Money(cls.GetValue(COL.TOTAL_AMT))
      pData(COL.ORG_DESCRIPTION) = Format_Org(pData(COL.ORG_FULLCODE)) & " " & pData(COL.Org_Name)
      
     mCArray.Add pData
   Next i
   
   For i = 1 To mCArray2.ItemCount
      Call cls.init(gSaSc, columnpipe, Rowcount, COL.count + mCArray2.ItemCount, rcode)
      Call cls.SetValue(i, "AMT_EXP_" & mCArray2(i, COL2.EXP_ID))
      For j = 1 To Rowcount
            mCArray(j, Org_Name + i) = Format_Money(cls.GetValue(i))
      Next j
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

Private Sub cmdFindOrgName_Click(Index As Integer)
On Error GoTo ErrHandle
Call OnCmdOrgClick(MskOrg2Accs163, txtOrg2Accs163)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub chkOption_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkOption_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkOption_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkOption_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If chkToFile.value = CHECKED Then
      cmdToFile.Enabled = True

      txtToFile.Locked = False
      txtToFile.text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.text = ""
      txtToFile.Locked = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   Err.Raise gErrhandler.LastErrNo, "chkToFile_Click", gErrhandler.LastErrMsg
End Sub


Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Call ClearField
   Call ClearGrid
   txtYearAccs163.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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

Private Sub cmdFindOrgName1_Click()
On Error GoTo ErrHandle
Call OnCmdOrgClick(MskOrgAccs163, txtOrgAccs163)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdFindOrgName2_Click()
On Error GoTo ErrHandle
Call OnCmdOrgClick(MskOrg2Accs163, txtOrg2Accs163)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   Err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle

   If Not mShowPrintPreview Then
      If Not ValidateFileName(Trim$(txtToFile.text)) Then
         GoTo BEFORE_EXIT
      End If
   End If
   
   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid

   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.initGrid = mCGridEX
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   cls.set_CONDITION = mCondition
   cls.ExportFileOnly = Not mShowPrintPreview

   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.text)) Then Unload frmPreview: GoTo BEFORE_EXIT
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT

   If mShowPrintPreview Then
      Call Openform_Child(frmPreview, frmMain.hWnd, True)
   Else
      Call GetResMsg(0, GetMsg(Export_Complete), "", vbInformation, MSG_TITLE_INFORMATION)
   End If

  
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

   
   If Not Validate Then GoTo BEFORE_EXIT
   
   If Not LoadData Then
      iMode = Initial
      mLock.UnlockUI
      If txtYearAccs163.Visible And txtYearAccs163.Enabled Then txtYearAccs163.SetFocus
   Else
      iMode = Ready
      mLock.UnlockUI
      If grdEX.Visible And grdEX.Enabled Then grdEX.SetFocus
   End If

   
   Call setModePrint(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdSearch_Click", gErrhandler.LastErrMsg
End Sub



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

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   SCREEN_NO = "ACCM102"
   Me.tag = SCREEN_NO
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mCArray2 = New CgrdArray
   
   mShowPrintPreview = False

   Call InitForm_Style(Me, True, True)
   Call Init_Grid
   Call SetTabIndex
   
   iMode = Initial
   Call setModePrint(iMode)
   
   Colcount = 0
   
   MskOrgAccs163.text = Format_Org(gUser.ORG_FULLCODE)
   MskOrgAccs163.tag = gUser.ORG_ID
   txtOrgAccs163.text = gUser.Org_Name

   MskOrg2Accs163.text = Format_Org(gUser.ORG_FULLCODE)
   MskOrg2Accs163.tag = gUser.ORG_ID
   txtOrg2Accs163.text = gUser.Org_Name
   
   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs163.Enabled = True
      cmdFindOrgName1.Enabled = True
   Else
      MskOrgAccs163.Enabled = False
      cmdFindOrgName1.Enabled = False
   End If
   
    If gUser.ORG_CENTER = "Y" Then
      MskOrg2Accs163.Enabled = True
      cmdFindOrgName2.Enabled = True
   Else
      MskOrg2Accs163.Enabled = False
      cmdFindOrgName2.Enabled = False
   End If
   
   If mShowPrintPreview Then
      cmdPrint.Caption = "พิมพ์"
   Else
      cmdPrint.Caption = "นำลงไฟล์"
   End If
BEFORE_EXIT:
   If Not mLock.UnlockUI Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock.UnlockUI Then mLock.UnlockUI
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

Private Sub setModePrint(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case Mode
      Case Initial
         cmdPrint.Visible = True
         cmdPrint.Enabled = False
         chkToFile.value = UNCHECKED
         chkToFile.Enabled = False
         txtToFile.text = ""
         txtToFile.Locked = True
         cmdToFile.Enabled = False
         
      Case Ready
         cmdPrint.Visible = True
         cmdPrint.Enabled = True
         chkToFile.Enabled = True
         
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setModePrint")
   Err.Raise gErrhandler.LastErrNo, "setModePrint", gErrhandler.LastErrMsg
End Sub

Private Sub MskOrg2Accs163_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrg2Accs163.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg2Accs163_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrg2Accs163_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskOrg2Accs163)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg2Accs163_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs163_Change()

On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgAccs163.text = ""
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs163_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs163_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskOrgAccs163)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs163_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs163_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
      If Not GetOrg_Acc(cls, MskOrgAccs163) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgAccs163.text = cls.Org_Name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs163_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrg2Accs163_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, MskOrg2Accs163) Then
         GoTo BEFORE_EXIT
   End If
   txtOrg2Accs163.text = cls.Org_Name
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrg2Accs163_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtYearAccs163.TabIndex = Index
   Index = Index + 1
   chkOption.TabIndex = Index
   Index = Index + 1
   MskOrgAccs163.TabIndex = Index
   Index = Index + 1
   cmdFindOrgName1.TabIndex = Index
   Index = Index + 1
   txtOrgAccs163.TabIndex = Index
   Index = Index + 1
   cmdFindOrgName2.TabIndex = Index
   Index = Index + 1
   MskOrg2Accs163.TabIndex = Index
   Index = Index + 1
   txtOrg2Accs163.TabIndex = Index
   Index = Index + 1

   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdClear.TabIndex = Index
   Index = Index + 1
   grdEX.TabIndex = Index
   Index = Index + 1
   cmdPrint.TabIndex = Index
   Index = Index + 1
   chkToFile.TabIndex = Index
   Index = Index + 1
   txtToFile.TabIndex = Index
   Index = Index + 1
   cmdToFile.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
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

Private Sub txtYearAccs163_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccs163_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYearAccs163_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtYearAccs163)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYearAccs163_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetPrintCondition()
On Error GoTo ErrHandle
   Dim pCondition As String
   Dim separateChar As String
   Dim strTemp As String

   mCondition = ""
   separateChar = ""
   
   If Not Trim$(txtYearAccs163.text) = "" Then
      mCondition = mCondition & separateChar & Label5.Caption & " : " & txtYearAccs163.text
      separateChar = ", "
   End If
   
   If Not MskOrgAccs163.text = gConstOrgAddressFormat Then
      mCondition = mCondition & separateChar & Label1.Caption & " " & MskOrgAccs163.text & " : " & txtOrgAccs163.text
      If Not MskOrg2Accs163.text = gConstOrgAddressFormat Then
         mCondition = mCondition & separateChar & " " & Label2.Caption & " " & MskOrg2Accs163.text & " : " & txtOrg2Accs163.text
      End If
      separateChar = ", "
   End If
   
   strTemp = ""
   If chkOption.value Then
      strTemp = "ใช่"
   Else
      strTemp = "ไม่ใช่"
   End If
   mCondition = mCondition & separateChar & chkOption.Caption & " : " & strTemp
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPrintCondition")
   Err.Raise gErrhandler.LastErrNo, "SetPrintCondition", gErrhandler.LastErrMsg
End Sub

