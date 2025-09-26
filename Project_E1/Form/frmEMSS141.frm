VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS141 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7200
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11730
   LinkTopic       =   "Form1"
   ScaleHeight     =   7200
   ScaleWidth      =   11730
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4250
      TabIndex        =   26
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   4
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1395
      TabIndex        =   5
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2820
      TabIndex        =   6
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8970
      TabIndex        =   7
      Top             =   6705
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   11715
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Height          =   1650
         Left            =   120
         TabIndex        =   21
         Top             =   4560
         Width           =   11295
         Begin VB.CheckBox chkStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้งาน"
            Height          =   255
            Left            =   1920
            TabIndex        =   3
            Top             =   1280
            Width           =   825
         End
         Begin EMS.SmartTextBox txtPositionName 
            Height          =   315
            Left            =   1920
            TabIndex        =   1
            Top             =   560
            Width           =   6855
            _extentx        =   12091
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   100
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS141.frx":0000
            textfont        =   "frmEMSS141.frx":002C
         End
         Begin EMS.SmartTextBox txtPositionCode 
            Height          =   315
            Left            =   1920
            TabIndex        =   0
            Top             =   200
            Width           =   975
            _extentx        =   1720
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   4
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS141.frx":0058
            textfont        =   "frmEMSS141.frx":0084
         End
         Begin EMS.SmartTextBox txtRemark 
            Height          =   315
            Left            =   1920
            TabIndex        =   2
            Top             =   920
            Width           =   6855
            _extentx        =   12091
            _extenty        =   556
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            maxlength       =   250
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS141.frx":00B0
            textfont        =   "frmEMSS141.frx":00DC
         End
         Begin VB.Label lblStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1335
            TabIndex        =   25
            Top             =   1275
            Width           =   465
         End
         Begin VB.Label lblRemark 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รายละเอียด"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   945
            TabIndex        =   24
            Top             =   920
            Width           =   810
         End
         Begin VB.Label lblPositionCode 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "รหัสตำแหน่ง"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   870
            TabIndex        =   23
            Top             =   195
            Width           =   885
         End
         Begin VB.Label lblPositionName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ชื่อตำแหน่งเจ้าหน้าที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   330
            TabIndex        =   22
            Top             =   560
            Width           =   1440
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   375
         Left            =   120
         TabIndex        =   10
         Top             =   6240
         Width           =   11535
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   600
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   15
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxlength       =   32
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS141.frx":0108
            textfont        =   "frmEMSS141.frx":0134
         End
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3300
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   15
            Width           =   2055
            _extentx        =   3625
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS141.frx":0160
            textfont        =   "frmEMSS141.frx":018C
            alignment       =   2
            alignment       =   2
         End
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6240
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   15
            Width           =   1995
            _extentx        =   3519
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxlength       =   32
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS141.frx":01B8
            textfont        =   "frmEMSS141.frx":01E4
         End
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9300
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   15
            Width           =   2175
            _extentx        =   3836
            _extenty        =   556
            backcolor       =   14737632
            borderwidth     =   0
            borderstyle     =   0
            bordercolor     =   0
            disableforecolor=   0
            locked          =   -1  'True
            maxlength       =   0
            maxvalue        =   0
            scrollbars      =   0
            tabonenter      =   0   'False
            text            =   ""
            id              =   ""
            fixlength       =   0
            textfont        =   "frmEMSS141.frx":0210
            textfont        =   "frmEMSS141.frx":023C
            alignment       =   2
            alignment       =   2
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   120
            TabIndex        =   18
            Top             =   60
            Width           =   555
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   17
            Top             =   60
            Width           =   855
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   8340
            TabIndex        =   16
            Top             =   60
            Width           =   915
         End
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   5520
            TabIndex        =   15
            Top             =   60
            Width           =   735
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4335
         Left            =   120
         TabIndex        =   19
         Top             =   240
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   7646
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   1
         Column(1)       =   "frmEMSS141.frx":0268
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS141.frx":0330
         FormatStyle(2)  =   "frmEMSS141.frx":048C
         FormatStyle(3)  =   "frmEMSS141.frx":053C
         FormatStyle(4)  =   "frmEMSS141.frx":05F0
         FormatStyle(5)  =   "frmEMSS141.frx":06C8
         FormatStyle(6)  =   "frmEMSS141.frx":0780
         FormatStyle(7)  =   "frmEMSS141.frx":0860
         ImageCount      =   0
         PrinterProperties=   "frmEMSS141.frx":0880
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   8
      Top             =   6705
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   20
      Top             =   6705
      Visible         =   0   'False
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS141"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const TITLE_NAME = "ข้อมูลตำแหน่ง"
Private Const MODULE_NAME = "frmEMSS141"
Private Const SCREEN_ID = "EMSS141"

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private iMode As Enum_ScrMode
Private CurrentRow As Long

Private Const CONST_POS_CODE_MAX_LENGTH = 4
Private Const CONST_COL_COUNT = 8

Private Enum COL
   Position_Code = 0
   Position_Name = 1
   Remark = 2
   Status = 3
   Create_User = 4
   Create_Date = 5
   Update_User = 6
   Update_Date = 7
End Enum

'==================================== SUB PROGRAM ==============================

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
   Next obj
   
   chkStatus.value = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetControl(pFlag As Boolean)
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Locked = Not pFlag
      End If

      If TypeOf obj Is CheckBox Then
         obj.enabled = pFlag
      End If
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControl")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   
   If Trim$(txtPositionCode.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblPositionCode.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPositionCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(txtPositionCode.Text) Or Len(Trim$(txtPositionCode.Text)) <> CONST_POS_CODE_MAX_LENGTH Then
      Call GetResMsg(0, GetMsg(Invalid_Data, lblPositionCode.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPositionCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtPositionName.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, lblPositionName.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtPositionName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGrid(ByVal pCode As String)
On Error GoTo ErrHandle
   
   Dim i As Long
   For i = 1 To mCArray.ItemCount
      If pCode = mCArray.data(i, COL.Position_Code) Then
         grdData.row = i
         
         txtPositionCode.Text = mCArray.data(i, COL.Position_Code)
         txtPositionName.Text = mCArray.data(i, COL.Position_Name)
         txtRemark.Text = mCArray.data(i, COL.Remark)
   
         If mCArray.data(i, COL.Status) = ACTIVE_NAME Then
            chkStatus.value = 1
         Else
            chkStatus.value = 0
         End If
         
         txtCreateUser.Text = mCArray.data(i, COL.Create_User)
         txtCreateDate.Text = mCArray.data(i, COL.Create_Date)
         txtUpdateUser.Text = mCArray.data(i, COL.Update_User)
         txtUpdateDate.Text = mCArray.data(i, COL.Update_Date)
         
         Exit For
      End If
   Next
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_Focus_Grid")
   Err.Raise gErrhandler.LastErrNo, "Set_Focus_Grid", gErrhandler.LastErrMsg
End Sub

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสตำแหน่ง", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อตำแหน่ง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะ", 1, jgexAlignCenter)
   m_TotalWidth = 8

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 600)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim pData(CONST_COL_COUNT) As String
   Dim i As Long
   Dim pCode As String
   
   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_PositionCode As String
   Dim out_PositionName As String
   Dim out_Remark As String
   Dim out_status As String
   Dim out_CreateUser As String
   Dim out_CreateDate As String
   Dim out_UpdateUser As String
   Dim out_UpdateDate As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_PositionCode As Long
   Dim lng_PositionName As Long
   Dim lng_Remark As Long
   Dim lng_STATUS As Long
   Dim lng_CreateUser As Long
   Dim lng_CreateDate As Long
   Dim lng_UpdateUser As Long
   Dim lng_UpdateDate As Long
   Dim blnEOF As Boolean
   
   LoadData = False

   mCArray.Clear
   mCGridEx.Rebind
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not modUtil.CallService(gSaSc, "E1_LstPosition", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   out_PositionCode = SASDGetValue(gSaSc, rcode, "POS_CODE")
   out_PositionName = SASDGetValue(gSaSc, rcode, "POS_NAME")
   out_Remark = SASDGetValue(gSaSc, rcode, "REMARK")
   out_status = SASDGetValue(gSaSc, rcode, "STATUS")
   out_CreateUser = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   out_CreateDate = SASDGetValue(gSaSc, rcode, "CREATE_DATETIME")
   out_UpdateUser = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   out_UpdateDate = SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME")
   Rowcount = val(SASDGetValue(gSaSc, rcode, row_count))
   
   lng_PositionCode = 1
   lng_PositionName = 1
   lng_Remark = 1
   lng_STATUS = 1
   lng_CreateUser = 1
   lng_CreateDate = 1
   lng_UpdateUser = 1
   lng_UpdateDate = 1
   
   For i = 0 To Rowcount - 1
      pData(COL.Position_Code) = Trim$(GetParam(out_PositionCode, lng_PositionCode, blnEOF))
      pData(COL.Position_Name) = Trim$(GetParam(out_PositionName, lng_PositionName, blnEOF))
      pData(COL.Remark) = Trim$(GetParam(out_Remark, lng_Remark, blnEOF))
      
      pData(COL.Status) = Trim$(GetParam(out_status, lng_STATUS, blnEOF))
      If pData(COL.Status) = ACTIVE_CODE Then
         pData(COL.Status) = ACTIVE_NAME
      Else
         pData(COL.Status) = CANCEL_NAME
      End If
   
      pData(COL.Create_User) = Trim$(GetParam(out_CreateUser, lng_CreateUser, blnEOF))
      pData(COL.Create_Date) = modDate.ThaiDate(Trim$(GetParam(out_CreateDate, lng_CreateDate, blnEOF)))
      pData(COL.Update_User) = Trim$(GetParam(out_UpdateUser, lng_UpdateUser, blnEOF))
      pData(COL.Update_Date) = modDate.ThaiDate(Trim$(GetParam(out_UpdateDate, lng_UpdateDate, blnEOF)))
      mCArray.Add pData
   Next i
   
   mCGridEx.Rebind
   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Code As String
   Dim Name As String
   Dim Remark As String
   Dim Status As String
   Dim pMsgDetail  As String
   Dim pMsg As String
   Dim pCode As String

   SaveData = False

   Code = Trim$(txtPositionCode.Text)
   Name = Trim$(txtPositionName.Text)
   Remark = Trim$(txtRemark.Text)
   
   If chkStatus.value = 0 Then
      Status = CANCEL_CODE
   Else
      Status = ACTIVE_CODE
   End If
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POS_CODE", Code) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POS_NAME", Name) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", Remark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "STATUS", Status) Then GoTo BEFORE_EXIT
   
   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "E1_InsPosition", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   Else: iMode = edit
      If Not modUtil.CallService(gSaSc, "E1_UpdPosition", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If
   
   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Code As String

   DeleteData = False
   Code = Trim$(mCArray.data(grdData.RowIndex(grdData.row), COL.Position_Code))

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POS_CODE", Code) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_DelPosition", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim frm As frmEMSS143
   Set frm = New frmEMSS143
   
   Load frm
   frm.Show vbModal
    
   If frm.PositionCode <> "" Then
      Call SetFocusGrid(frm.PositionCode)
   End If

BEFORE_EXIT:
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

'================================== EVENT ======================================

Private Sub Form_Load()
On Error GoTo ErrHandle

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"

   Call InitForm_Style(Me, True, True)
   Call initGrid

   Call LoadData
   
   Call SetControl(False)
   
   If grdData.ItemCount > 0 Then
      iMode = Ready
   Else
      iMode = Initial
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEx = Nothing
   Set mCArray = Nothing
   Set frmEMSS141 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not mCArray Is Nothing Then
      If mCArray.ItemCount > 0 Then
      
         If grdData.row = -1 Then
            grdData.row = 0
         End If
      
         txtPositionCode.Text = mCArray(grdData.row, COL.Position_Code)
         txtPositionName.Text = mCArray(grdData.row, COL.Position_Name)
         txtRemark.Text = mCArray(grdData.row, COL.Remark)
         
         If mCArray(grdData.row, COL.Status) = ACTIVE_NAME Then
            chkStatus.value = 1
         Else
            chkStatus.value = 0
         End If
         
         txtCreateUser.Text = mCArray(grdData.row, COL.Create_User)
         txtCreateDate.Text = mCArray(grdData.row, COL.Create_Date)
         txtUpdateUser.Text = mCArray(grdData.row, COL.Update_User)
         txtUpdateDate.Text = mCArray(grdData.row, COL.Update_Date)
      End If
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= Button ================================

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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim Code As String
   Code = mCArray(grdData.row, COL.Position_Code)
   
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   
   Call SetMode(Me, iMode)
   Call ClearField
   Call SetControl(False)
   Call SetFocusGrid(Code)
   
   txtPositionCode.enabled = True
   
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

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = Add
   
   Call ClearField
   Call SetControl(True)
   Call SetMode(Me, iMode)
   
   mLock.UnlockUI
   txtPositionCode.SetFocus
   chkStatus.value = 1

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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   
   Call SetControl(True)
   Call SetMode(Me, iMode)
   
   mLock.UnlockUI
   txtPositionCode.enabled = False
   txtPositionName.SetFocus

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

Private Sub cmdSave_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   
   Dim Code As String
   Code = Trim$(txtPositionCode.Text)

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not SaveData Then GoTo BEFORE_EXIT
   
   Call LoadData
   If grdData.ItemCount = 0 Then
      iMode = Initial
      mLock.UnlockUI
   Else
      iMode = Ready
   End If
   
   Call SetFocusGrid(Code)
   Call SetControl(False)
   Call SetMode(Me, iMode)
   
  txtPositionCode.enabled = True
  Screen.MousePointer = vbDefault
   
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
   Else
      grdData.row = sRow
      Call grdData_RowColChange(grdData.row, 1)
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
