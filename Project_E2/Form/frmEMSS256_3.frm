VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS256_3 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "แก้ไขอัตราค่าเช่า [EMSS256_3]"
   ClientHeight    =   4515
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11715
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4515
   ScaleWidth      =   11715
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   3960
      Left            =   45
      TabIndex        =   2
      Top             =   45
      Width           =   11625
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   2
         Left            =   6780
         Style           =   1  'Graphical
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   580
         Width           =   315
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   2
         Left            =   5625
         TabIndex        =   16
         Top             =   580
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   0
         Left            =   6780
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   180
         Width           =   315
      End
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Index           =   1
         Left            =   3240
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   580
         Width           =   315
      End
      Begin EMS.SmartTextBox txtDocNo 
         Height          =   315
         Left            =   2100
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   180
         Width           =   2190
         _ExtentX        =   3863
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin GridEX20.GridEX grdData1 
         Height          =   2235
         Left            =   90
         TabIndex        =   6
         Top             =   1650
         Width           =   11445
         _ExtentX        =   20188
         _ExtentY        =   3942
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
         FormatStyle(1)  =   "frmEMSS256_3.frx":0000
         FormatStyle(2)  =   "frmEMSS256_3.frx":00E0
         FormatStyle(3)  =   "frmEMSS256_3.frx":023C
         FormatStyle(4)  =   "frmEMSS256_3.frx":02EC
         FormatStyle(5)  =   "frmEMSS256_3.frx":03A0
         FormatStyle(6)  =   "frmEMSS256_3.frx":0478
         FormatStyle(7)  =   "frmEMSS256_3.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS256_3.frx":0550
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   0
         Left            =   5625
         TabIndex        =   7
         Top             =   180
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Index           =   1
         Left            =   2100
         TabIndex        =   8
         Top             =   580
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         Enabled         =   0   'False
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtRemark 
         Height          =   315
         Left            =   2100
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   960
         Width           =   7905
         _ExtentX        =   13944
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   250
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
         Caption         =   "วันที่สิ้นสุด"
         Height          =   255
         Left            =   4800
         TabIndex        =   15
         Top             =   600
         Width           =   855
      End
      Begin VB.Label lblEquipMakeName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000014&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   2085
         TabIndex        =   14
         Top             =   1320
         Width           =   1905
      End
      Begin VB.Label lblDocDate 
         BackColor       =   &H80000014&
         Caption         =   "ลงวันที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   1
         Left            =   5040
         TabIndex        =   13
         Top             =   240
         Width           =   555
      End
      Begin VB.Label lblDocNo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Caption         =   "เลขที่หนังสืออนุมัติ"
         ForeColor       =   &H00404040&
         Height          =   255
         Left            =   765
         TabIndex        =   12
         Top             =   240
         Width           =   1305
      End
      Begin VB.Label lblEffDate 
         BackColor       =   &H80000014&
         Caption         =   "วันที่เริ่มใช้"
         ForeColor       =   &H00000000&
         Height          =   255
         Index           =   2
         Left            =   1245
         TabIndex        =   11
         Top             =   600
         Width           =   825
      End
      Begin VB.Label lblRemark 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000014&
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   1245
         TabIndex        =   10
         Top             =   960
         Width           =   825
      End
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8940
      TabIndex        =   1
      Top             =   4080
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10335
      TabIndex        =   0
      Top             =   4080
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS256_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS256_3"
Private Const SCREEN_ID = "EMSS256_3"
Private Const TITLE_NAME = "แก้ไขอัตราค่าเช่า"

Private mRateID As String
Private mEqMakeCode As String
Private mRentGroupCode As String
Private mEqModelCode As String
Private mEqYyyy As String
Private mRateDohFlag As String

Private m_Cancel As Boolean
Private mArrayData As CgrdArray
Private mArrayDataReturn As CgrdArray

' *********************** For Grid ************************
Private Const CONST_COL_COUNT = 34
Private Const CONST_CODE = 0 'รหัส-กลุ่มเครื่องจักร
Private Const CONST_NAME = 1 'ชื่อยี่ห้อเครื่องจักรกล
Private Const CONST_EQ_MODEL_NAME = 2 'รุ่น
Private Const CONST_EQ_YYYY = 3 'ปี
Private Const CONST_RENT_GROUP_NAME = 4 'ชื่อกลุ่ม
Private Const CONST_RENT_TYPE_NAME = 5 'ประเภทค่าเช่า
Private Const CONST_MONTH_RATE_STEP = 6 'ขั้นอัตราค่าเช่า (เดือน)
Private Const CONST_RATE01_AMT = 7
Private Const CONST_RATE02_AMT = 8
Private Const CONST_RATE03_AMT = 9
Private Const CONST_RATE04_AMT = 10
Private Const CONST_RATE05_AMT = 11
Private Const CONST_RATE06_AMT = 12
Private Const CONST_RATE07_AMT = 13
Private Const CONST_RATE08_AMT = 14
Private Const CONST_RATE09_AMT = 15
Private Const CONST_RATE10_AMT = 16
Private Const CONST_RATE11_AMT = 17
Private Const CONST_RATE12_AMT = 18
Private Const CONST_RATE13_AMT = 19
Private Const CONST_RATE14_AMT = 20
Private Const CONST_RATE15_AMT = 21
Private Const CONST_RATE16_AMT = 22
Private Const CONST_RATE17_AMT = 23
Private Const CONST_RATE18_AMT = 24
Private Const CONST_RATE19_AMT = 25
Private Const CONST_RATE20_AMT = 26
Private Const CONST_TMP_EQ_MAKE_CODE = 27
Private Const CONST_TMP_RENT_GROUP_CODE = 28
Private Const CONST_TMP_RENT_TYPE_CODE = 29
Private Const CONST_TMP_RATE_D_ID = 30
Private Const CONST_TMP_EQ_MODEL_CODE = 31
Private Const CONST_TMP_EQ_YYYY = 32

Private mDataValue As String
Private mFlagForPoint As Boolean
Private mColIndex As Long

'Grid
Private mGridEX1 As CGridEX
Private mArray1 As CgrdArray

Public Property Get SelectCancel() As Boolean
      SelectCancel = m_Cancel
End Property

Public Property Let gARRAY_DATA(ByVal pData As CgrdArray)
     Set mArrayData = New CgrdArray
     Call mArrayData.init(CONST_COL_COUNT)
     mArrayData.Clear
     Set mArrayData = pData
End Property

Public Property Get gARRAY_DATA_RETURN() As CgrdArray
     Set gARRAY_DATA_RETURN = mArrayDataReturn
End Property

Private Sub cmdCancel_Click()
   Unload Me
End Sub


Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
    'Call UpdateRateEquipModelD
    If GetListData Then
       m_Cancel = False
       Me.Hide
    End If
    'Unload Me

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


Private Function GetListData() As Boolean
On Error GoTo ErrHandle
   Dim pData() As String
   Dim i As Long
   Dim j As Long
   Dim k As Long

   Dim pTmpCodeDesc As String: Dim pTmpNameDesc As String
   Dim pTmpRentTypeName As String: Dim pTmpValueDesc As String
   Dim pTmpEqModelName As String: Dim pTmpEqYyyy As String
   Dim pTmpRate1ForCheck As String: Dim pTmpAllRateForCheck As Long
      
   Dim pPointCheck As Long
      
   Dim pTmp1 As String: Dim pTmp2 As String
   Dim pTmp3 As String: Dim pTmp4 As String
   Dim pTmp5 As String: Dim pTmp6 As String
   Dim pFlagCheck As Boolean
      
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   GetListData = False
   
   For i = 1 To mArrayData.ItemCount
      pTmp3 = mArray1(i, CONST_CODE)
      pData(CONST_CODE) = pTmp3
      If pTmp3 <> "" Then
         pTmpCodeDesc = pTmp3
      End If
      pTmp4 = mArray1(i, CONST_NAME)
      pData(CONST_NAME) = pTmp4
      If pTmp4 <> "" Then
         pTmpNameDesc = pTmp4
      End If
      pTmp5 = mArray1(i, CONST_EQ_MODEL_NAME)
      pData(CONST_EQ_MODEL_NAME) = pTmp5
      If pTmp5 <> "" Then
         pTmpEqModelName = pTmp5
      End If
      pTmp6 = mArray1(i, CONST_EQ_YYYY)
      pData(CONST_EQ_YYYY) = pTmp6
      If pTmp6 <> "" Then
         pTmpEqYyyy = pTmp6
      End If
      
      pData(CONST_RENT_GROUP_NAME) = mArray1(i, CONST_RENT_GROUP_NAME)
      pTmpRentTypeName = mArray1(i, CONST_RENT_TYPE_NAME)
      pData(CONST_RENT_TYPE_NAME) = pTmpRentTypeName
      pData(CONST_MONTH_RATE_STEP) = mArray1(i, CONST_MONTH_RATE_STEP)
      
      
    pFlagCheck = False
    k = 1
     pTmpRate1ForCheck = ""
     pTmpAllRateForCheck = 0
    
   
     ' *** For j = 6 To 25
     For j = CONST_RATE01_AMT To CONST_RATE20_AMT
        pTmpValueDesc = mArray1(i, j)
        pTmp1 = Format_Number(pTmpValueDesc, 2, False)
        If CDbl(pTmp1) > 0 Then
           pPointCheck = InStr(pTmpValueDesc, ".")
           If pPointCheck = 0 Then
              If Len(pTmpValueDesc) > 7 Then
                 Call MsgBox("อัตราค่าเช่า " & pTmpCodeDesc & " " & pTmpNameDesc & " " & pTmpRentTypeName & " ขั้นที่ " & CStr(k) & " ไม่ถูกต้อง เนื่องจากอัตราค่าเช่ามากเกินกว่าที่กำหนด " & " โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
                 mLock.UnlockUI
                 mArrayDataReturn.Clear
                 GoTo BEFORE_EXIT
              End If
           Else
               Dim pLenthBehindPoint As Long
               pLenthBehindPoint = Len(Mid$(pTmpValueDesc, pPointCheck + 1))
               If pLenthBehindPoint > 2 Then
                 Call MsgBox("อัตราค่าเช่า " & pTmpCodeDesc & " " & pTmpNameDesc & " " & pTmpRentTypeName & " ขั้นที่ " & CStr(k) & " ไม่ถูกต้อง เนื่องจากจุดทศนิยมต้องไม่เกิน 2 ตำแหน่ง " & " โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
                 mLock.UnlockUI
                 mArrayDataReturn.Clear
                 GoTo BEFORE_EXIT
               End If
           End If

           If pFlagCheck Then
              If CDbl(Format_Number(pTmp2, 2, False)) < CDbl(pTmp1) Then
                 Call MsgBox("อัตราค่าเช่า " & pTmpCodeDesc & " " & pTmpNameDesc & " " & pTmpEqModelName & " " & pTmpEqYyyy & " " & pTmpRentTypeName & " ขั้นที่ " & CStr(k) & " ไม่ถูกต้อง เนื่องจากค่าต้องน้อยกว่าหรือเท่ากับ " & CStr(pTmp2) & " โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
                 mLock.UnlockUI
                 mArrayDataReturn.Clear
                 GoTo BEFORE_EXIT
              Else
                 pTmp2 = pTmpValueDesc
              End If
           Else
              pTmp2 = pTmpValueDesc
           End If
           pFlagCheck = True
        End If
        
        ' *** j = 4
        If j = CONST_RATE01_AMT Then
              pTmpRate1ForCheck = pTmpValueDesc
        Else
           pTmpAllRateForCheck = Format_Number(pTmpAllRateForCheck, 2, False) + val(Format_Number(pTmpValueDesc, 2, False))
        End If
      
        k = k + 1
      Next j
        
      If pTmpAllRateForCheck > 0 Then
         If pTmpRate1ForCheck = "" Then
            Call GetResMsg(0, GetMsg(Missing_Data, "อัตราค่าเช่า " & pTmpCodeDesc & " " & pTmpNameDesc & " " & pTmpEqModelName & " " & pTmpEqYyyy & " " & pTmpRentTypeName & " ขั้นที่ 1 "), , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mArrayDataReturn.Clear
            GoTo BEFORE_EXIT
         ElseIf val(Format_Number(pTmpRate1ForCheck, 2, False)) <= 0 Then
            Call MsgBox("ข้อมูลอัตราค่าเช่า " & pTmpCodeDesc & " " & pTmpNameDesc & " " & pTmpEqModelName & " " & pTmpEqYyyy & " " & pTmpRentTypeName & " ขั้นที่ 1 ต้องไม่เท่ากับ 0" & " โปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            mArrayDataReturn.Clear
            GoTo BEFORE_EXIT
         End If
      End If
      
      pData(CONST_RATE01_AMT + 1) = mArray1(i, CONST_RATE01_AMT)
      pData(CONST_RATE02_AMT + 1) = mArray1(i, CONST_RATE02_AMT)
      pData(CONST_RATE03_AMT + 1) = mArray1(i, CONST_RATE03_AMT)
      pData(CONST_RATE04_AMT + 1) = mArray1(i, CONST_RATE04_AMT)
      pData(CONST_RATE05_AMT + 1) = mArray1(i, CONST_RATE05_AMT)
      pData(CONST_RATE06_AMT + 1) = mArray1(i, CONST_RATE06_AMT)
      pData(CONST_RATE07_AMT + 1) = mArray1(i, CONST_RATE07_AMT)
      pData(CONST_RATE08_AMT + 1) = mArray1(i, CONST_RATE08_AMT)
      pData(CONST_RATE09_AMT + 1) = mArray1(i, CONST_RATE09_AMT)
      pData(CONST_RATE10_AMT + 1) = mArray1(i, CONST_RATE10_AMT)
      pData(CONST_RATE11_AMT + 1) = mArray1(i, CONST_RATE11_AMT)
      pData(CONST_RATE12_AMT + 1) = mArray1(i, CONST_RATE12_AMT)
      pData(CONST_RATE13_AMT + 1) = mArray1(i, CONST_RATE13_AMT)
      pData(CONST_RATE14_AMT + 1) = mArray1(i, CONST_RATE14_AMT)
      pData(CONST_RATE15_AMT + 1) = mArray1(i, CONST_RATE15_AMT)
      pData(CONST_RATE16_AMT + 1) = mArray1(i, CONST_RATE16_AMT)
      pData(CONST_RATE17_AMT + 1) = mArray1(i, CONST_RATE17_AMT)
      pData(CONST_RATE18_AMT + 1) = mArray1(i, CONST_RATE18_AMT)
      pData(CONST_RATE19_AMT + 1) = mArray1(i, CONST_RATE19_AMT)
      pData(CONST_RATE20_AMT + 1) = mArray1(i, CONST_RATE20_AMT)
      pData(CONST_TMP_EQ_MAKE_CODE + 1) = mArray1(i, CONST_TMP_EQ_MAKE_CODE)
      pData(CONST_TMP_RENT_GROUP_CODE + 1) = mArray1(i, CONST_TMP_RENT_GROUP_CODE)
      pData(CONST_TMP_RENT_TYPE_CODE + 1) = mArray1(i, CONST_TMP_RENT_TYPE_CODE)
      pData(CONST_TMP_RATE_D_ID + 1) = mArray1(i, CONST_TMP_RATE_D_ID)
      pData(CONST_TMP_EQ_MODEL_CODE + 1) = mArray1(i, CONST_TMP_EQ_MODEL_CODE)
      pData(CONST_TMP_EQ_YYYY + 1) = mArray1(i, CONST_TMP_EQ_YYYY)
      
      mArrayDataReturn.Add (pData)
   Next i

   GetListData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetListData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function


Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim i As Long
   
   m_Cancel = True
   
   Call RenderHeader
   
   Call InitForm_Style(Me, True, True, True)
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
   For i = cmdDate.LBound To cmdDate.UBound
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
      cmdDate(i).Enabled = False
   Next i
   
   
   
   'Call RenderHeader
   Call InitGrid1
   
   Set mArrayDataReturn = New CgrdArray
   Call mArrayDataReturn.init(CONST_COL_COUNT)
   mArrayDataReturn.Clear
   
   Call RenderDataForUpdate
   
   'Call GetRateEquipModelD
   'Call LoadGridData1
   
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

Private Sub RenderHeader()
On Error GoTo ErrHandle

Dim frm As frmEMSS256

   Set frm = frmEMSS256

   'Frm.Show vbModal
   
   mRateID = frm.gRATE_ID
   txtDocNo.Text = frm.gDOC_NO
   mskDate(0).Text = frm.gDOC_DATE
   mskDate(1).Text = frm.gEFF_DATE
   mskDate(2).Text = frm.gEXP_DATE
   txtRemark.Text = frm.gREMARK
   
   mEqMakeCode = frm.gEQ_MAKE_CODE
   mRentGroupCode = frm.gRENT_GROUP_CODE
   mRateDohFlag = frm.gRATE_DOH_FLAG
   
   'lblRateEquipModelName.Caption = frm.gRATE_RENT_GROUP_NAME

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderHeader")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub InitGrid1()
On Error GoTo ErrHandle
   Dim m_GXColumns() As GXColumn
   Dim m_ColCount As Long
   Dim m_TotalWidth As Long
   Dim i As Long
   Set mArray1 = New CgrdArray
   Set mGridEX1 = New CGridEX
   
   Call modUtil.Grid_Init_Default(grdData1, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัส-กลุ่มเครื่องจักรกล", 12, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อเครื่องจักรกล", 13, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รุ่น", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปี", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มเครื่องจักรกล", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทค่าเช่า", 8, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ช่วงการปรับอัตราค่าเช่า (เดือน)", 12, jgexAlignRight)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 1", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 2", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 3", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 4", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 5", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 6", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 7", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 8", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 9", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 10", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 11", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 12", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 13", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 14", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 15", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 16", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 17", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 18", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 19", 10, jgexAlignRight, , 10)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ขั้นที่ 20", 10, jgexAlignRight, , 10)

   m_TotalWidth = 75
   
   Dim F As JSFormatStyle
   Dim f2 As JSFormatStyle
   '...
   
   'Hidden
   
   '...
   
   Call modUtil.CrateGrid(grdData1, m_GXColumns, m_TotalWidth, 350)
   Call mArray1.init(CONST_COL_COUNT)
   Call mGridEX1.InitObject(grdData1, mArray1, , False)
   mGridEX1.AutoSortColumn = False
   mGridEX1.NotColumnResize = True
   
   Set F = grdData1.FormatStyles.Add("ColumnCells")
   Set f2 = grdData1.FormatStyles.Add("ColumnCells2")

   F.BackColor = RGB(251, 251, 180)

'   grdData1.Columns(5).CellStyle = "ColumnCells"
'   grdData1.Columns(6).CellStyle = "ColumnCells"
'   grdData1.Columns(7).CellStyle = "ColumnCells"
   grdData1.Columns(8).CellStyle = "ColumnCells"
   grdData1.Columns(9).CellStyle = "ColumnCells"
   grdData1.Columns(10).CellStyle = "ColumnCells"
   grdData1.Columns(11).CellStyle = "ColumnCells"
   grdData1.Columns(12).CellStyle = "ColumnCells"
   grdData1.Columns(13).CellStyle = "ColumnCells"
   grdData1.Columns(14).CellStyle = "ColumnCells"
   grdData1.Columns(15).CellStyle = "ColumnCells"
   grdData1.Columns(16).CellStyle = "ColumnCells"
   grdData1.Columns(17).CellStyle = "ColumnCells"
   grdData1.Columns(18).CellStyle = "ColumnCells"
   grdData1.Columns(19).CellStyle = "ColumnCells"
   grdData1.Columns(20).CellStyle = "ColumnCells"
   grdData1.Columns(21).CellStyle = "ColumnCells"
   grdData1.Columns(22).CellStyle = "ColumnCells"
   grdData1.Columns(23).CellStyle = "ColumnCells"
   grdData1.Columns(24).CellStyle = "ColumnCells"
   grdData1.Columns(25).CellStyle = "ColumnCells"
   grdData1.Columns(26).CellStyle = "ColumnCells"
   grdData1.Columns(27).CellStyle = "ColumnCells"


   grdData1.Columns(8).EditType = jgexEditTextBox
   grdData1.Columns(9).EditType = jgexEditTextBox
   grdData1.Columns(10).EditType = jgexEditTextBox
   grdData1.Columns(11).EditType = jgexEditTextBox
   grdData1.Columns(12).EditType = jgexEditTextBox
   grdData1.Columns(13).EditType = jgexEditTextBox
   grdData1.Columns(14).EditType = jgexEditTextBox
   grdData1.Columns(15).EditType = jgexEditTextBox
   grdData1.Columns(16).EditType = jgexEditTextBox
   grdData1.Columns(17).EditType = jgexEditTextBox
   grdData1.Columns(18).EditType = jgexEditTextBox
   grdData1.Columns(19).EditType = jgexEditTextBox
   grdData1.Columns(20).EditType = jgexEditTextBox
   grdData1.Columns(21).EditType = jgexEditTextBox
   grdData1.Columns(22).EditType = jgexEditTextBox
   grdData1.Columns(23).EditType = jgexEditTextBox
   grdData1.Columns(24).EditType = jgexEditTextBox
   grdData1.Columns(25).EditType = jgexEditTextBox
   grdData1.Columns(26).EditType = jgexEditTextBox
   grdData1.Columns(27).EditType = jgexEditTextBox
   
   mGridEX1.Prompt_Clear
'   mGridEX1.Prompt_Add (5)
'   mGridEX1.Prompt_Add (6)
'   mGridEX1.Prompt_Add (7)
   mGridEX1.Prompt_Add (8)
   mGridEX1.Prompt_Add (9)
   mGridEX1.Prompt_Add (10)
   mGridEX1.Prompt_Add (11)
   mGridEX1.Prompt_Add (12)
   mGridEX1.Prompt_Add (13)
   mGridEX1.Prompt_Add (14)
   mGridEX1.Prompt_Add (15)
   mGridEX1.Prompt_Add (16)
   mGridEX1.Prompt_Add (17)
   mGridEX1.Prompt_Add (18)
   mGridEX1.Prompt_Add (19)
   mGridEX1.Prompt_Add (20)
   mGridEX1.Prompt_Add (21)
   mGridEX1.Prompt_Add (22)
   mGridEX1.Prompt_Add (23)
   mGridEX1.Prompt_Add (24)
   mGridEX1.Prompt_Add (25)
   mGridEX1.Prompt_Add (26)
   mGridEX1.Prompt_Add (27)
   
   For i = 8 To 27
      grdData1.Columns(i).Width = 1380
   Next i



   mGridEX1.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub RenderDataForUpdate()
On Error GoTo ErrHandle
   Dim pData() As String
   Dim i As Long
   
   mArray1.Clear
   mGridEX1.Rebind
   
   ReDim pData(CONST_COL_COUNT - 1)
   
   For i = 1 To mArrayData.ItemCount
      pData(CONST_CODE) = mArrayData(i, CONST_CODE)
      pData(CONST_NAME) = mArrayData(i, CONST_NAME)
      pData(CONST_EQ_MODEL_NAME) = mArrayData(i, CONST_EQ_MODEL_NAME)
      pData(CONST_EQ_YYYY) = mArrayData(i, CONST_EQ_YYYY)
      pData(CONST_RENT_GROUP_NAME) = mArrayData(i, CONST_RENT_GROUP_NAME)
      pData(CONST_RENT_TYPE_NAME) = mArrayData(i, CONST_RENT_TYPE_NAME)
      pData(CONST_MONTH_RATE_STEP) = mArrayData(i, CONST_MONTH_RATE_STEP)
      pData(CONST_RATE01_AMT) = mArrayData(i, CONST_RATE01_AMT)
      pData(CONST_RATE02_AMT) = mArrayData(i, CONST_RATE02_AMT)
      pData(CONST_RATE03_AMT) = mArrayData(i, CONST_RATE03_AMT)
      pData(CONST_RATE04_AMT) = mArrayData(i, CONST_RATE04_AMT)
      pData(CONST_RATE05_AMT) = mArrayData(i, CONST_RATE05_AMT)
      pData(CONST_RATE06_AMT) = mArrayData(i, CONST_RATE06_AMT)
      pData(CONST_RATE07_AMT) = mArrayData(i, CONST_RATE07_AMT)
      pData(CONST_RATE08_AMT) = mArrayData(i, CONST_RATE08_AMT)
      pData(CONST_RATE09_AMT) = mArrayData(i, CONST_RATE09_AMT)
      pData(CONST_RATE10_AMT) = mArrayData(i, CONST_RATE10_AMT)
      pData(CONST_RATE11_AMT) = mArrayData(i, CONST_RATE11_AMT)
      pData(CONST_RATE12_AMT) = mArrayData(i, CONST_RATE12_AMT)
      pData(CONST_RATE13_AMT) = mArrayData(i, CONST_RATE13_AMT)
      pData(CONST_RATE14_AMT) = mArrayData(i, CONST_RATE14_AMT)
      pData(CONST_RATE15_AMT) = mArrayData(i, CONST_RATE15_AMT)
      pData(CONST_RATE16_AMT) = mArrayData(i, CONST_RATE16_AMT)
      pData(CONST_RATE17_AMT) = mArrayData(i, CONST_RATE17_AMT)
      pData(CONST_RATE18_AMT) = mArrayData(i, CONST_RATE18_AMT)
      pData(CONST_RATE19_AMT) = mArrayData(i, CONST_RATE19_AMT)
      pData(CONST_RATE20_AMT) = mArrayData(i, CONST_RATE20_AMT)
      pData(CONST_TMP_EQ_MAKE_CODE) = mArrayData(i, CONST_TMP_EQ_MAKE_CODE)
      pData(CONST_TMP_RENT_GROUP_CODE) = mArrayData(i, CONST_TMP_RENT_GROUP_CODE)
      pData(CONST_TMP_RENT_TYPE_CODE) = mArrayData(i, CONST_TMP_RENT_TYPE_CODE)
      pData(CONST_TMP_RATE_D_ID) = mArrayData(i, CONST_TMP_RATE_D_ID)
      pData(CONST_TMP_EQ_MODEL_CODE) = mArrayData(i, CONST_TMP_EQ_MODEL_CODE)
      pData(CONST_TMP_EQ_YYYY) = mArrayData(i, CONST_TMP_EQ_YYYY)
      
      mArray1.Add (pData)
   Next i

   mGridEX1.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RenderDataForUpdate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData1_BeforeColEdit(ByVal ColIndex As Integer, ByVal Cancel As GridEX20.JSRetBoolean)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mColIndex = ColIndex

   Dim pTmp1 As String
   Dim IndexColumn As Long

   IndexColumn = ColIndex
   pTmp1 = grdData1.GetRowData(1).value(IndexColumn)

   If Trim(pTmp1) = "" Then
      mFlagForPoint = False
   Else
      If InStr(pTmp1, ".") = 0 Then
         mFlagForPoint = False
      Else
         mFlagForPoint = True
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData1_BeforeColEdit")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData1_AfterColEdit(ByVal ColIndex As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim pDataValue As String
   Dim pHavePoint As Long
   Dim pTmp1 As String
   Dim IndexColumn As Long
   
   IndexColumn = ColIndex
   
   pDataValue = grdData1.GetRowData(1).value(IndexColumn)
   If pDataValue <> "" Then
      pHavePoint = InStr(pDataValue, ".")
      If pHavePoint <> 0 Then
         pTmp1 = Mid$(pDataValue, pHavePoint, Len(pDataValue) - pHavePoint)
         If pTmp1 = "" Then
            grdData1.value(mColIndex) = Mid$(pDataValue, 1, pHavePoint - 1)
         End If
      End If

   End If

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData1_AfterColEdit")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData1_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

'   If KeyAscii <> Asc(".") Then
'      If (KeyAscii < Asc("0") Or KeyAscii > Asc("9")) And KeyAscii <> 8 Then KeyAscii = 0
'   End If

   If mFlagForPoint Then
      If (KeyAscii < Asc("0") Or KeyAscii > Asc("9")) And KeyAscii <> 8 Then KeyAscii = 0
   Else
      If KeyAscii <> Asc(".") Then
         If (KeyAscii < Asc("0") Or KeyAscii > Asc("9")) And KeyAscii <> 8 Then KeyAscii = 0
      ElseIf KeyAscii = Asc(".") Then
         mFlagForPoint = True
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData1_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub grdData1_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim pDataValue As String
Dim pDataLength As Long
Dim pHavePoint As Long
Dim pBetweenLength As Long 'ช่วงตำแหน่งระหว่าง จุดทศนิยม กับ ตำแหน่งท้ายที่สุด
Dim pTmp1 As String
Dim pTmp2 As String
   
   pDataValue = grdData1.value(mColIndex)
   mDataValue = pDataValue
   pDataLength = Len(pDataValue)
   pHavePoint = InStr(pDataValue, ".")
      
   If pHavePoint > 0 Then
   ' *** มีทศนิยม
      pBetweenLength = pDataLength - pHavePoint
      pTmp1 = Mid$(pDataValue, pHavePoint + 1, pBetweenLength)
      If Len(pTmp1) > 2 Then
         pTmp2 = Mid$(pDataValue, 1, pHavePoint)
         mDataValue = pTmp2 & Mid$(pTmp1, 1, 2)
         grdData1.value(mColIndex) = mDataValue
      End If
   Else
   ' *** ไม่มีทศนิยม
      If Len(pDataValue) > 7 Then
         mDataValue = Mid$(pDataValue, 1, 7)
         grdData1.value(mColIndex) = mDataValue
         GoTo BEFORE_EXIT
      End If
      mFlagForPoint = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData1_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
