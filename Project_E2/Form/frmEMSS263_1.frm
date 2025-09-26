VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS263_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   7155
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10560
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7155
   ScaleWidth      =   10560
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   9270
      TabIndex        =   8
      Top             =   6690
      Width           =   1230
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   75
      TabIndex        =   7
      Top             =   6690
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1365
      Left            =   75
      TabIndex        =   0
      Top             =   0
      Width           =   10425
      Begin EMS.SmartTextBox txtRenterCode 
         Height          =   315
         Left            =   1845
         TabIndex        =   2
         Top             =   585
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   5
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin VB.ComboBox cboRentType 
         Height          =   315
         ItemData        =   "frmEMSS263_1.frx":0000
         Left            =   1845
         List            =   "frmEMSS263_1.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   225
         Width           =   2655
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   8790
         TabIndex        =   6
         Top             =   585
         Width           =   1335
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   8790
         TabIndex        =   5
         Top             =   225
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtRenterTaxID 
         Height          =   315
         Left            =   5520
         TabIndex        =   3
         Top             =   585
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   20
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox txtRenterName 
         Height          =   315
         Left            =   1845
         TabIndex        =   4
         Top             =   945
         Width           =   2655
         _ExtentX        =   4683
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   100
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin VB.Label lblRenterTaxID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "เลขประจำตัวผู้เสียภาษี"
         Height          =   255
         Index           =   3
         Left            =   3600
         TabIndex        =   13
         Top             =   585
         Width           =   1815
      End
      Begin VB.Label lblRenterName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อผู้เช่า"
         Height          =   195
         Index           =   2
         Left            =   1215
         TabIndex        =   12
         Top             =   945
         Width           =   555
      End
      Begin VB.Label lblRentType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทผู้เช่า"
         Height          =   195
         Index           =   1
         Left            =   855
         TabIndex        =   11
         Top             =   225
         Width           =   915
      End
      Begin VB.Label lblRenterCode 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสผู้เช่า"
         Height          =   195
         Index           =   0
         Left            =   1125
         TabIndex        =   10
         Top             =   585
         Width           =   645
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5250
      Left            =   75
      TabIndex        =   9
      Top             =   1380
      Width           =   10425
      _ExtentX        =   18389
      _ExtentY        =   9260
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS263_1.frx":0004
      FormatStyle(2)  =   "frmEMSS263_1.frx":00E4
      FormatStyle(3)  =   "frmEMSS263_1.frx":0240
      FormatStyle(4)  =   "frmEMSS263_1.frx":02F0
      FormatStyle(5)  =   "frmEMSS263_1.frx":03A4
      FormatStyle(6)  =   "frmEMSS263_1.frx":047C
      FormatStyle(7)  =   "frmEMSS263_1.frx":0534
      ImageCount      =   0
      PrinterProperties=   "frmEMSS263_1.frx":0554
   End
End
Attribute VB_Name = "frmEMSS263_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS263_1"
Private Const SCREEN_ID = "EMSS263_1"
Private Const TITLE_NAME = "ค้นหาผู้เช่า"
Private msData() As String
Private mlRowCount As Long
Private m_lMousePointer As Long
Private mCArray As CgrdArray
Private mCGridEX As CGridEX

Private mArrRenterType() As String

Private mRenterTypeCode As String
Private mRenterTypeName As String
Private mRenterID As String
Private mRenterCode As String
Private mRenterName As String
Private mRenterTaxID As String
Private mStatus As String

Private Const CONST_COL_COUNT = 8

Private Const CONST_SEQ_NUMBER = 0
Private Const CONST_RENTER_TYPE_NAME = 1
Private Const CONST_RENTER_CODE = 2
Private Const CONST_RENTER_NAME = 3
Private Const CONST_RENTER_TAX_ID = 4
Private Const CONST_RENTER_ID = 5
Private Const CONST_STATUS = 6
Private Const CONST_RENTER_TYPE_CODE = 7


Private Const CONST_SERVICE_OPTION_1 = "1"
Private Const CONST_A = "A"

Private isShowAllOrg As Boolean
Private m_Cancel As Boolean

Public Property Let ShowAllOrg(value As Boolean)
   isShowAllOrg = value
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property

Public Property Get gRENTER_ID() As String
   gRENTER_ID = mRenterID
End Property

Public Property Get gRENTER_CODE() As String
   gRENTER_CODE = mRenterCode
End Property

Public Property Get gRENTER_NAME() As String
   gRENTER_NAME = mRenterName
End Property

Public Property Get gRENTER_TYPE_CODE() As String
   gRENTER_TYPE_CODE = mRenterTypeCode
End Property

Public Property Get gStatus() As String
   gStatus = mStatus
End Property


Private Sub initCombo()
On Error GoTo ErrHandle

   If Not modCombo.LoadDataCboRenterType(cboRentType, mArrRenterType, isShowAllOrg, True) Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initCombo")
   Err.Raise gErrhandler.LastErrNo, "initCombo", gErrhandler.LastErrMsg
End Sub
Private Sub LoadData()
On Error GoTo ErrHandle
   Dim pData() As String
   
   Dim pDataCollection As Collection
   Dim cRenter As clsRenter
   
   Dim i As Long
   Dim Rowcount As Long
   Dim sRenterTypeNameTmp As String
  
     Set pDataCollection = LstRenter(CONST_SERVICE_OPTION_1, "", mRenterCode, mRenterName, mRenterTypeCode, CONST_A, "", mRenterTaxID)
  
     If pDataCollection Is Nothing Then
        cmdChoose.Visible = False
        mCArray.Clear
        mCGridEX.Rebind
        GoTo BEFORE_EXIT
     End If
  
     mCArray.Clear
     mCGridEX.Rebind
  
    Rowcount = pDataCollection.count

    ReDim pData(CONST_COL_COUNT - 1) As String
   
   sRenterTypeNameTmp = ""
   
   For i = 1 To Rowcount
         Set cRenter = pDataCollection.Item(i)
         
         pData(CONST_SEQ_NUMBER) = i
         
         If cRenter.gRenterType = gRenterType.Doh_Renter Then
            sRenterTypeNameTmp = gRenterType.Doh_Renter_Name
         ElseIf cRenter.gRenterType = gRenterType.Other_Gov_Renter Then
            sRenterTypeNameTmp = gRenterType.Other_Gov_Renter_Name
         ElseIf cRenter.gRenterType = gRenterType.Jur_Renter Then
            sRenterTypeNameTmp = gRenterType.Jur_Renter_Name
         ElseIf cRenter.gRenterType = gRenterType.Per_Renter Then
            sRenterTypeNameTmp = gRenterType.Per_Renter_Name
         End If
     
         pData(CONST_RENTER_TYPE_NAME) = sRenterTypeNameTmp
         pData(CONST_RENTER_CODE) = cRenter.gRenterCode
         pData(CONST_RENTER_NAME) = cRenter.gRenterFirstName
         pData(CONST_RENTER_TAX_ID) = cRenter.gRenterTaxID
         pData(CONST_RENTER_ID) = cRenter.gRenterID
         pData(CONST_STATUS) = cRenter.gStatus
         pData(CONST_RENTER_TYPE_CODE) = cRenter.gRenterType
                  
         mCArray.Add pData

   Next i
  
   mCGridEX.Rebind
   
   cmdChoose.Visible = True
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub


Private Sub GetDataInput()
On Error GoTo ErrHandle
   
   mRenterTypeCode = ""
   mRenterTypeName = ""
   
   If Trim$(cboRentType.Text) <> "" Then
      mRenterTypeCode = Trim$(mArrRenterType(cboRentType.listindex, 0))
      mRenterTypeName = Trim$(mArrRenterType(cboRentType.listindex, 1))
   End If
   
   mRenterCode = Trim$(txtRenterCode.Text)
   mRenterName = Trim$(txtRenterName.Text)
   mRenterTaxID = Trim$(txtRenterTaxID.Text)
   
BEFORE_EXIT:
    Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDataInput")
   Err.Raise gErrhandler.LastErrNo, "GetDataInput", gErrhandler.LastErrMsg
End Sub


Private Sub initGrid()
On Error GoTo ErrHandle
Dim i As Long
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)
   
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 6, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทผู้เช่า", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสผู้เช่า", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อผู้เช่า", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขประจำตัวผู้เสียภาษี", 4, jgexAlignCenter)

   m_TotalWidth = 43

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   Call mCGridEX.Rebind
   grdData.Columns(1).Width = 675
   grdData.Columns(2).Width = 2955
   grdData.Columns(3).Width = 1050
   grdData.Columns(4).Width = 3435
   grdData.Columns(5).Width = 2010

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
    Exit Sub
ErrHandle:
    Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
    Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   
   If Not MyChooseClick Then GoTo BEFORE_EXIT
   m_Cancel = False
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearField

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
Unload Me

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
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
    
    m_Cancel = True
    
   Call GetDataInput
   Call LoadData


   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub Form_Load()
 Set mLock = New clsLockUI
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCArray = New CgrdArray
   Set mCGridEX = New CGridEX
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   Call initCombo

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
  
   cmdChoose.Visible = False
   m_Cancel = True
  
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   
   If mCArray.ItemCount <> 0 Then
      mRenterID = mCArray.data(grdData.RowIndex(grdData.row), CONST_RENTER_ID)
      mRenterCode = mCArray.data(grdData.RowIndex(grdData.row), CONST_RENTER_CODE)
      mRenterName = mCArray.data(grdData.RowIndex(grdData.row), CONST_RENTER_NAME)
      mRenterTypeCode = mCArray.data(grdData.RowIndex(grdData.row), CONST_RENTER_TYPE_CODE)
      mStatus = mCArray.data(grdData.RowIndex(grdData.row), CONST_STATUS)
         
      m_Cancel = False
      Unload Me
   End If

   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function


Private Sub ClearField()
On Error GoTo ErrHandle
   
   cboRentType.listindex = -1
   txtRenterCode.Text = ""
   txtRenterName.Text = ""
   txtRenterTaxID.Text = ""
   
   mRenterID = ""
   mRenterTypeCode = ""
   mRenterTypeName = ""
   mRenterCode = ""
   mRenterName = ""
   mRenterTaxID = ""
   mStatus = ""
   
   mCArray.Clear
   mCGridEX.Rebind
   
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
