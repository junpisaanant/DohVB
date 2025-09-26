VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmACCS168 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7380
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12060
   ForeColor       =   &H00FFFFFF&
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7380
   ScaleWidth      =   12060
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ออก"
      Height          =   375
      Left            =   10505
      TabIndex        =   1
      Top             =   6570
      Width           =   1210
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   6570
      Width           =   1210
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8580
      Top             =   6525
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   0
      TabIndex        =   6
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1605
         Left            =   90
         TabIndex        =   7
         Top             =   120
         Width           =   11535
         Begin VB.Frame Frame6 
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Height          =   375
            Left            =   2220
            TabIndex        =   18
            Top             =   1100
            Width           =   5175
            Begin VB.OptionButton Option2 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ที่เบิกจ่ายหรือกันเงินแล้ว"
               Height          =   315
               Left            =   1530
               TabIndex        =   20
               Top             =   50
               Width           =   2055
            End
            Begin VB.OptionButton Option1 
               BackColor       =   &H00FFFFFF&
               Caption         =   "ที่เบิกจ่ายแล้ว"
               Height          =   315
               Left            =   60
               TabIndex        =   19
               Top             =   50
               Value           =   -1  'True
               Width           =   1365
            End
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   10020
            TabIndex        =   11
            Top             =   680
            Width           =   1210
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   10020
            TabIndex        =   10
            Top             =   270
            Width           =   1210
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Index           =   0
            Left            =   3420
            Picture         =   "frmACCS168.frx":0000
            Style           =   1  'Graphical
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   750
            Width           =   375
         End
         Begin VB.CommandButton cmdFindOrgName1 
            Caption         =   "..."
            Height          =   315
            Left            =   3000
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   390
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgAccs168 
            Height          =   315
            Left            =   3405
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   390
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
         Begin MSMask.MaskEdBox MskOrgAccs168 
            Height          =   315
            Left            =   2250
            TabIndex        =   13
            Top             =   390
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox Mskdate 
            Height          =   315
            Index           =   0
            Left            =   2250
            TabIndex        =   14
            Top             =   750
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เรียกดูข้อมูล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1275
            TabIndex        =   17
            Top             =   1190
            Width           =   855
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1440
            TabIndex        =   16
            Top             =   450
            Width           =   690
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สิ้นสุด ณ วันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1185
            TabIndex        =   15
            Top             =   810
            Width           =   945
         End
      End
      Begin GridEX20.GridEX grdEX 
         Height          =   4665
         Left            =   90
         TabIndex        =   21
         Top             =   1755
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   8229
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
         FormatStyle(1)  =   "frmACCS168.frx":0700
         FormatStyle(2)  =   "frmACCS168.frx":085C
         FormatStyle(3)  =   "frmACCS168.frx":090C
         FormatStyle(4)  =   "frmACCS168.frx":09C0
         FormatStyle(5)  =   "frmACCS168.frx":0A98
         FormatStyle(6)  =   "frmACCS168.frx":0B50
         ImageCount      =   0
         PrinterProperties=   "frmACCS168.frx":0C30
      End
   End
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      Height          =   580
      Left            =   1350
      TabIndex        =   2
      Top             =   6480
      Width           =   7215
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File"
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   180
         Width           =   1005
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   6690
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1170
         TabIndex        =   5
         Top             =   150
         Width           =   5490
         _ExtentX        =   9684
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
Attribute VB_Name = "frmACCS168"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI

Private Const MODULE_NAME = "frmACCS168"
Private Const SCREEN_ID = "ACCS168"
Private Const TITLE_NAME = "สืบค้นทะเบียนคุมการผูกพันงบประมาณ"
Private CountAct As Long
Private Const FilterPic = "Text (*.txt)|*.txt"
Private mErrCode As Long

Private EXP As clsExpense

Private SCREEN_NO As String
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mCArray2 As CgrdArray
Private mCondition As String
Dim blnEOF As Boolean

Dim tmSum As Double
Private iMode As Enum_ScrMode
Dim Colcount As Integer

Private mShowPrintPreview As Boolean

Private Enum COL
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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 12, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินรวม", 7, jgexAlignRight)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Org_ID", 5, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ORG_FULLCODE", 5, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Org_name", 5, jgexAlignCenter, , , False)

   For i = 1 To mCArray2.ItemCount
      sEXPNAME = mCArray2(i, COL2.EXP_NAME)
      Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, sEXPNAME, 5, jgexAlignRight)
   Next i
      
      
   m_TotalWidth = 19
   Call CrateGrid(grdEX, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(COL.count + mCArray2.ItemCount)
   Call mCGridEx.InitObject(grdEX, mCArray, , False)

   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

Dim obj As control

   txtToFile.text = ""
   Mskdate(0).text = gConstMskDate
   
   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs168.text = gConstOrgFormat
      MskOrgAccs168.tag = ""
      txtOrgAccs168.text = ""

      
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
      mCGridEx.Rebind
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

If Not Global_Validate_OrgCode(MskOrgAccs168, txtOrgAccs168, "หน่วยงาน", False) Then
         mLock.UnlockUI
         MskOrgAccs168.SetFocus
         GoTo BEFORE_EXIT
End If

      If Not AccValidate_Date(Mskdate(0).text, "วันที่สิ้นสุด", True) Then
         mLock.UnlockUI
         Mskdate(0).SetFocus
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
   Dim rowCount2 As Long
   Dim i As Long
   Dim j As Long
   Dim k As Long
   Dim cls As clsPipeData
   Dim cls2 As clsPipeData
   
   Dim sBUDGET_YEAR As String
   Dim sDATE_FROM As String
   Dim sDATE_TO As String
   Dim sOption As String
   
   Dim sOrgFrom As String
   Dim sOrgTo As String
   Dim bFirstDetail As Boolean
   Dim sOldType As String
   Dim sStage As String
   Dim sTotal As Double
   Dim sTotal2 As Double
   Dim tmpi As Integer
   Dim totalSum As Double
   Dim total() As Double
   Dim totalAll As Double
   
   LoadData = False

   mCArray.Clear
   
   Call SetPrintCondition
   
   sDATE_FROM = Trim$(Mskdate(0).text)

          
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", MskOrgAccs168.tag) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COND_END_DATE", DateDMY2YMD(sDATE_FROM)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "COND_TYPE", CStr(IIf(Option1.value, "A", "B"))) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A1_SrhSpendMoneyDtl", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   
'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   If Option1.value Then Rowcount = val(SASDGetValue(gSaSc, rcode, "PAID_AMT_ROW_COUNT[1]"))
   If Option2.value Then
   Rowcount = val(SASDGetValue(gSaSc, rcode, "RESERVE_AMT_ROW_COUNT[0]"))
   rowCount2 = val(SASDGetValue(gSaSc, rcode, "PAID_AMT_ROW_COUNT[1]"))
   End If
   
   Colcount = val(SASDGetValue(gSaSc, rcode, "PAY_TYPE_ROW_COUNT"))
   Set cls = New clsPipeData
   Set cls2 = New clsPipeData
   Call cls.init(gSaSc, columnpipe, Rowcount, COL.count, rcode)
   Call cls2.init(gSaSc, columnpipe, Colcount, COL2.count, rcode)
   
   
   ReDim total(1 To Colcount) As Double

    If Option1.value Then
   Call cls.SetValue(COL.ORG_ID, "ORG_ID[1]")
   Call cls.SetValue(COL.ORG_FULLCODE, "ORG_FULLCODE[1]")
   Call cls.SetValue(COL.Org_Name, "ORG_NAME[1]")
   End If
   
   If Option2.value Then
   Call cls.SetValue(COL.ORG_ID, "ORG_ID[0]")
   Call cls.SetValue(COL.ORG_FULLCODE, "ORG_FULLCODE[0]")
   Call cls.SetValue(COL.Org_Name, "ORG_NAME[0]")
   End If
   
   
   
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
      pData(COL.ORG_ID) = cls.GetValue(COL.ORG_ID)
      pData(COL.ORG_FULLCODE) = cls.GetValue(COL.ORG_FULLCODE)
      pData(COL.Org_Name) = cls.GetValue(COL.Org_Name)
      pData(COL.ORG_DESCRIPTION) = Format_Org(pData(COL.ORG_FULLCODE)) & " " & pData(COL.Org_Name)

     mCArray.Add pData
   Next i
      
   If Option1.value Then
            For i = 1 To mCArray2.ItemCount
               Call cls.init(gSaSc, columnpipe, Rowcount, COL.count + mCArray2.ItemCount, rcode)
               Call cls.SetValue(i, "PAID_AMT_" & mCArray2(i, COL2.EXP_ID) & "[1]")
               For j = 1 To Rowcount
                     mCArray(j, COL.Org_Name + i) = Format_Money(cls.GetValue(i))
                     
                     mCArray(j, COL.TOTAL_AMT) = Format_Money(CDbl(Unformat_Money(mCArray(j, COL.TOTAL_AMT))) + CDbl(Unformat_Money(mCArray(j, Org_Name + i))))
                     
                     total(i) = total(i) + CDbl(Unformat_Money(mCArray(j, COL.Org_Name + i)))
               
               Next j
            Next i
   End If
   
   If Option2.value Then
            For i = 1 To mCArray2.ItemCount
               Call cls.init(gSaSc, columnpipe, Rowcount, COL.count + mCArray2.ItemCount, rcode)
               Call cls.SetValue(i, "PAID_AMT_" & mCArray2(i, COL2.EXP_ID) & "[1]")
               Call cls.SetValue(k, "RESERVED_AMT_" & mCArray2(i, COL2.EXP_ID) & "[0]")

                        For j = 1 To Rowcount
            
                        sTotal2 = cls.GetValue(k)
                        tmSum = sTotal2 + sTotal
                        mCArray(j, COL.Org_Name + i) = Format_Money(str(tmSum))
                        mCArray(j, COL.TOTAL_AMT) = Format_Money(CDbl(Unformat_Money(mCArray(j, COL.TOTAL_AMT))) + tmSum)
                        
                        total(i) = total(i) + CDbl(Unformat_Money(mCArray(j, COL.Org_Name + i)))
                        
                        Next j

            Next i
   End If
   
   Dim tmpOrgId2 As String
   Dim tmpOrgId1 As String
   Set cls2 = New clsPipeData
   If Option2.value Then
            Rowcount = gSaSc.SASDGetValue(rcode, "RESERVE_AMT_ROW_COUNT[0]")
            rowCount2 = val(gSaSc.SASDGetValue(rcode, "PAID_AMT_ROW_COUNT[1]"))
            
            Call cls.init(gSaSc, columnpipe, Rowcount, COL.count + mCArray2.ItemCount, rcode)
            Call cls.SetValue(COL.ORG_ID, "ORG_ID[0]")
            If rowCount2 > 0 Then
               Call cls2.init(gSaSc, columnpipe, rowCount2, COL.count + mCArray2.ItemCount, rcode)
               Call cls2.SetValue(COL.ORG_ID, "ORG_ID[1]")
            End If
         
            For i = 1 To mCArray2.ItemCount
               Call cls.SetValue(i + COL.Org_Name, "RESERVED_AMT_" & mCArray2(i, COL2.EXP_ID) & "[0]")
               If rowCount2 > 0 Then
                  Call cls2.SetValue(i + COL.Org_Name, "PAID_AMT_" & mCArray2(i, COL2.EXP_ID) & "[1]")
               End If
            Next i
            
            For i = 1 To rowCount2
            
               tmpOrgId1 = cls.GetValue(COL.ORG_ID)
               tmpOrgId2 = cls2.GetValue(COL.ORG_ID)
               
               For j = 1 To mCArray.ItemCount
                  If tmpOrgId2 = mCArray(j, COL.ORG_ID) Then
                     For k = COL.Org_Name + 1 To mCArray2.ItemCount
                        mCArray(j, k) = Unformat_Money(mCArray(j, k))
                        sTotal2 = cls2.GetValue(k)
                        sTotal2 = 0
                        mCArray(j, k) = CDbl(mCArray(j, k)) + sTotal2
                        mCArray(j, k) = Format_Money(mCArray(j, k))
                        
                        mCArray(j, TOTAL_AMT) = Format_Money(CDbl(Unformat_Money(mCArray(j, TOTAL_AMT))) + sTotal2)
                        total(k - COL.Org_Name) = total(k - COL.Org_Name) + sTotal2
                     
                     Next k
                  End If
               Next j
            Next i
            
            
   End If

   pData(COL.ORG_ID) = ""
   pData(COL.ORG_FULLCODE) = ""
   pData(COL.Org_Name) = ""
   pData(COL.ORG_DESCRIPTION) = "รวม"
   totalAll = 0
   
   For i = 1 To UBound(total)
      pData(COL.Org_Name + i) = Format_Money(str(total(i)))
      totalAll = totalAll + total(i)
   Next i
   pData(COL.TOTAL_AMT) = Format_Money(str(totalAll))
   
   mCArray.Add pData
   

   LoadData = True

BEFORE_EXIT:
   mCGridEx.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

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

Private Sub cmdCalen_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Call ClickCalendar(Mskdate.Item(Index))
If Not mLock Is Nothing Then mLock.UnlockUI
If Mskdate.Item(Index).Enabled Then Mskdate.Item(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   
   Call ClearField
   Call ClearGrid
   
   If MskOrgAccs168.Enabled = True Then MskOrgAccs168.SetFocus Else: Mskdate(0).SetFocus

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
Call OnCmdOrgClick(MskOrgAccs168, txtOrgAccs168)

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
   Set cls.initGrid = mCGridEx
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
      If MskOrgAccs168.Visible And MskOrgAccs168.Enabled Then MskOrgAccs168.SetFocus
   Else
      iMode = Ready
      mLock.UnlockUI
      If grdEX.Visible And grdEX.Enabled Then grdEX.SetFocus
   End If
   
   tmSum = 0
   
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
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Set mCArray2 = New CgrdArray
   
   mShowPrintPreview = False
   
   Call InitForm_Style(Me, True, True)
   Call Init_Grid
   Call SetTabIndex
   
   cmdCalen(0).Picture = LoadResPicture("CALENDAR", 0)

   iMode = Initial
   Call setModePrint(iMode)
   
   MskOrgAccs168.text = Format_Org(gUser.ORG_FULLCODE)
   MskOrgAccs168.tag = gUser.ORG_ID
   txtOrgAccs168.text = gUser.Org_Name

   
   If gUser.ORG_CENTER = "Y" Then
      MskOrgAccs168.Enabled = True
      cmdFindOrgName1.Enabled = True
   Else
      MskOrgAccs168.Enabled = False
      cmdFindOrgName1.Enabled = False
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

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Mskdate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(Mskdate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Mskdate_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "Mskdate_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub MskOrgAccs168_Change()

On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   txtOrgAccs168.text = ""
   MskOrgAccs168.tag = ""

   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs168_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs168_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(MskOrgAccs168)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs168_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgAccs168_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim cls As clsOrg
   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Not GetOrg_Acc(cls, MskOrgAccs168) Then
         GoTo BEFORE_EXIT
   End If
   txtOrgAccs168.text = cls.Org_Name
   MskOrgAccs168.tag = cls.ORG_ID
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgAccs168_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0

   MskOrgAccs168.TabIndex = Index
   Index = Index + 1
   txtOrgAccs168.TabIndex = Index
   Index = Index + 1
   Mskdate(0).TabIndex = Index
   Index = Index + 1
   Option1.TabIndex = Index
   Index = Index + 1
   Option2.TabIndex = Index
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

Private Sub Option1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Option1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Option2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   Call setModePrint(Initial)
   
   mCondition = ""
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Option2_Click")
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
         
   If Not MskOrgAccs168.text = gConstOrgAddressFormat Then
      mCondition = mCondition & separateChar & Label1.Caption & " " & MskOrgAccs168.text & " : " & txtOrgAccs168.text
      separateChar = ", "
   End If
   
   If Not Mskdate(0).text = gConstMskDate Then
      mCondition = mCondition & separateChar & Label7.Caption & " : " & Mskdate(0).text
   End If
   
   strTemp = ""
   If Option1.value Then
      strTemp = Option1.Caption
   ElseIf Option2.value Then
      strTemp = Option2.Caption
   End If
   mCondition = mCondition & separateChar & Label6.Caption & " : " & strTemp
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetPrintCondition")
   Err.Raise gErrhandler.LastErrNo, "SetPrintCondition", gErrhandler.LastErrMsg
End Sub

