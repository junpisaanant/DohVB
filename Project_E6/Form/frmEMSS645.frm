VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS645 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "รายละเอียดข้อบกพร่องในการนำเข้าไฟล์"
   ClientHeight    =   4965
   ClientLeft      =   1845
   ClientTop       =   3150
   ClientWidth     =   11055
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4965
   ScaleWidth      =   11055
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   525
      Left            =   1440
      TabIndex        =   3
      Top             =   4440
      Width           =   6555
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   6120
         TabIndex        =   6
         Top             =   120
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   180
         TabIndex        =   5
         Top             =   150
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1320
         TabIndex        =   4
         Top             =   150
         Width           =   4755
         _ExtentX        =   8387
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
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
      Begin MSComDlg.CommonDialog cmdDialog 
         Left            =   0
         Top             =   0
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         Filter          =   "*.txt"
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Enabled         =   0   'False
      Height          =   375
      Left            =   60
      TabIndex        =   1
      Top             =   4515
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   9705
      TabIndex        =   2
      Top             =   4515
      Width           =   1230
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4335
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   10920
      _ExtentX        =   19262
      _ExtentY        =   7646
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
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
      FormatStyle(1)  =   "frmEMSS645.frx":0000
      FormatStyle(2)  =   "frmEMSS645.frx":015C
      FormatStyle(3)  =   "frmEMSS645.frx":020C
      FormatStyle(4)  =   "frmEMSS645.frx":02C0
      FormatStyle(5)  =   "frmEMSS645.frx":0398
      FormatStyle(6)  =   "frmEMSS645.frx":0450
      FormatStyle(7)  =   "frmEMSS645.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS645.frx":0550
   End
End
Attribute VB_Name = "frmEMSS645"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS645"
Private Const FORM_TITLE = "รายละเอียดข้อบกพร่องในการนำเข้าไฟล์"
Private Const SCREEN_ID = "EMSS645"

Private Const CONST_SEQUENCE = 0
Private Const CONST_MAKE_CODE = 1
Private Const CONST_PART_CODE = 2
Private Const CONST_PART_NAME = 3
Private Const CONST_PART_TYPE_CODE = 4
Private Const CONST_UNIT_CODE = 5
Private Const CONST_XXX_DESC = 6
Private Const CONST_COL_COUNT = 7

Private mRcode As Long
Private mCGridEx As CGridEX
Private mCArray As CgrdArray

Public Property Let R_CODE(val As Long)
   mRcode = val
End Property


Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.enabled = False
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim mErrCode As Long
   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Load frmPreviewDialog

   Set cls.VSPrinter = frmPreviewDialog.mSVSP
   Set cls.InitGrid = mCGridEx
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = FORM_TITLE
   cls.SET_ORIENTATION = orLandscape
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreviewDialog.mSVSP.SaveFile = True
      frmPreviewDialog.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreviewDialog.mSVSP.OpenSaveFile
   Else
      frmPreviewDialog.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT

  frmPreviewDialog.Show vbModal, Me

BEFORE_EXIT:
   If Not frmPreviewDialog Is Nothing Then Set frmPreviewDialog = Nothing
   If Not cls Is Nothing Then Set cls = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

'###############################################
'##                                              Property                                                    ##
'###############################################

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle
    
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   Me.tag = SCREEN_ID

   Call InitForm_Style(Me)
   
   Call InitGrid
   Call SetInitControlProperty
   Call SetTabIndex
   Call InitData
   Call Loaddata
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub
Private Sub Loaddata()
On Error GoTo ErrHandle
Dim i As Long
Dim row As Long
Dim cls As clsPipeData
Dim pData() As String
   mCArray.Clear
   
   Set cls = New clsPipeData
   row = gSaSc.SASDGetValue(mRcode, "ROW_COUNT")
   
   Call cls.init(gSaSc, ColumnPipe, row, CONST_COL_COUNT, mRcode)
   
   Call cls.SetValue(CONST_SEQUENCE, "ORDER_NO")
   Call cls.SetValue(CONST_PART_CODE, "PART_CODE")
   Call cls.SetValue(CONST_PART_NAME, "PART_NAME")
   Call cls.SetValue(CONST_MAKE_CODE, "MAKE_CODE")
   Call cls.SetValue(CONST_PART_TYPE_CODE, "PART_TYPE_CODE")
   Call cls.SetValue(CONST_UNIT_CODE, "UNIT_CODE")
   
   Call cls.SetValue(CONST_XXX_DESC, "LACK")

   For i = 0 To row - 1
      ReDim pData(CONST_COL_COUNT) As String
      pData(CONST_SEQUENCE) = cls.GetValue(CONST_SEQUENCE)
      pData(CONST_MAKE_CODE) = cls.GetValue(CONST_MAKE_CODE)
      pData(CONST_PART_CODE) = cls.GetValue(CONST_PART_CODE)
      pData(CONST_PART_NAME) = cls.GetValue(CONST_PART_NAME)
      pData(CONST_PART_TYPE_CODE) = cls.GetValue(CONST_PART_TYPE_CODE)
      pData(CONST_UNIT_CODE) = cls.GetValue(CONST_UNIT_CODE)
   
      pData(CONST_XXX_DESC) = cls.GetValue(CONST_XXX_DESC)
      
      mCArray.Add pData
   Next i
   
   mCGridEx.Rebind
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Loaddata")
   Err.Raise gErrhandler.LastErrNo, "Loaddata", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmEMSS645 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################



'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitData()
On Error GoTo ErrHandle
   
   Me.Caption = FORM_TITLE & " [" & SCREEN_ID & "]"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   grdData.TabIndex = Index
   Index = Index + 1
   cmdPrint.TabIndex = Index
   Index = Index + 1
   fraToFile.TabIndex = Index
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

Private Sub SetInitControlProperty()
On Error GoTo ErrHandle
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetInitControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetInitControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสยี่ห้อ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อพัสดุ", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทพัสดุ", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยนับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียดข้อบกพร่อง", 6, jgexAlignLeft)




   m_TotalWidth = 29

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   grdData.Columns(1).Width = 600
   grdData.Columns(2).Width = 1065
   grdData.Columns(3).Width = 2300
   grdData.Columns(4).Width = 2505
   grdData.Columns(5).Width = 1770
   grdData.Columns(6).Width = 1170
   grdData.Columns(7).Width = 6300
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False
   grdData.ColumnAutoResize = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitgrdData")
   Err.Raise gErrhandler.LastErrNo, "InitgrdData", gErrhandler.LastErrMsg
End Sub
