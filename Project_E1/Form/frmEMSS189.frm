VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS189 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7230
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11805
   LinkTopic       =   "Form1"
   ScaleHeight     =   7230
   ScaleWidth      =   11805
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   585
      Left            =   1410
      TabIndex        =   22
      Top             =   6480
      Width           =   6045
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5400
         TabIndex        =   19
         Top             =   150
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   18
         Top             =   210
         Width           =   1095
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1290
         TabIndex        =   23
         Top             =   180
         Width           =   4020
         _ExtentX        =   7091
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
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
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10290
      TabIndex        =   20
      Top             =   6600
      Width           =   1335
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   45
      TabIndex        =   17
      Top             =   6600
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1785
      Left            =   45
      TabIndex        =   21
      Top             =   30
      Width           =   11625
      Begin VB.CommandButton cmdRentGroup_From 
         Caption         =   "..."
         Height          =   300
         Left            =   2895
         Style           =   1  'Graphical
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   990
         Width           =   315
      End
      Begin VB.CommandButton cmdRentGroup_To 
         Caption         =   "..."
         Height          =   300
         Left            =   7035
         Style           =   1  'Graphical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   990
         Width           =   315
      End
      Begin VB.CommandButton cmdIn_id_to 
         Caption         =   "..."
         Height          =   300
         Left            =   7035
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   630
         Width           =   315
      End
      Begin VB.CommandButton cmdIn_id 
         Caption         =   "..."
         Height          =   300
         Left            =   2910
         Style           =   1  'Graphical
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   630
         Width           =   315
      End
      Begin VB.CommandButton cmdOrgId_From 
         Caption         =   "..."
         Height          =   300
         Left            =   2895
         Style           =   1  'Graphical
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   1350
         Width           =   315
      End
      Begin VB.CommandButton cmdOrgId_To 
         Caption         =   "..."
         Height          =   300
         Left            =   7035
         Style           =   1  'Graphical
         TabIndex        =   13
         TabStop         =   0   'False
         Top             =   1350
         Width           =   315
      End
      Begin VB.ComboBox cboType 
         Height          =   315
         Left            =   6120
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   270
         Width           =   2205
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10110
         TabIndex        =   14
         Top             =   270
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10110
         TabIndex        =   15
         Top             =   630
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2010
         TabIndex        =   0
         Top             =   270
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   4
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
      Begin EMS.SmartTextBox txtRentCode_From 
         Height          =   315
         Left            =   2010
         TabIndex        =   6
         Top             =   990
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtRentName_From 
         Height          =   315
         Left            =   3270
         TabIndex        =   26
         TabStop         =   0   'False
         Top             =   990
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtRentCode_To 
         Height          =   315
         Left            =   6120
         TabIndex        =   8
         Top             =   990
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtRentName_To 
         Height          =   315
         Left            =   7395
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   990
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtEngId_From 
         Height          =   315
         Left            =   2010
         TabIndex        =   2
         Top             =   630
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtEngName_from 
         Height          =   315
         Left            =   3270
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   630
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin EMS.SmartTextBox txtEngId_To 
         Height          =   315
         Left            =   6120
         TabIndex        =   4
         Top             =   630
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxValue        =   0
         MaxLength       =   2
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
      Begin EMS.SmartTextBox txtEngName_to 
         Height          =   315
         Left            =   7395
         TabIndex        =   29
         TabStop         =   0   'False
         Top             =   630
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   556
         BackColor       =   14737632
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
      Begin MSMask.MaskEdBox mskOrgid_from 
         Height          =   315
         Left            =   2010
         TabIndex        =   10
         Top             =   1350
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName_From 
         Height          =   315
         Left            =   3270
         TabIndex        =   30
         Top             =   1350
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
         MaxValue        =   99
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
      Begin EMS.SmartTextBox txtOrgName_To 
         Height          =   315
         Left            =   7395
         TabIndex        =   31
         Top             =   1350
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         InputStyle      =   1
         MaxValue        =   99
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
      Begin MSMask.MaskEdBox mskOrgid_To 
         Height          =   315
         Left            =   6120
         TabIndex        =   12
         Top             =   1350
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label lblRentGroup 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "กลุ่มเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   720
         TabIndex        =   37
         Top             =   1020
         Width           =   1215
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5700
         TabIndex        =   36
         Top             =   1020
         Width           =   315
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   5850
         TabIndex        =   35
         Top             =   660
         Width           =   180
      End
      Begin VB.Label lblEngId 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Caption         =   "รหัสเครื่องจักรกล"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   750
         TabIndex        =   34
         Top             =   660
         Width           =   1200
      End
      Begin VB.Label lblOrgId 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ศูนย์เครื่องจักรกลต้นสังกัด"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   90
         TabIndex        =   33
         Top             =   1380
         Width           =   1860
      End
      Begin VB.Label Label8 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   5850
         TabIndex        =   32
         Top             =   1350
         Width           =   195
      End
      Begin VB.Label lblType 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทความต้องการ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   4560
         TabIndex        =   25
         Top             =   300
         Width           =   1470
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1020
         TabIndex        =   24
         Top             =   300
         Width           =   870
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4605
      Left            =   45
      TabIndex        =   16
      Top             =   1830
      Width           =   11625
      _ExtentX        =   20505
      _ExtentY        =   8123
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      PreviewRowLines =   3
      HeaderStyle     =   2
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      BackColorBkg    =   16777215
      ColumnHeaderHeight=   285
      IntProp1        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS189.frx":0000
      FormatStyle(2)  =   "frmEMSS189.frx":00E0
      FormatStyle(3)  =   "frmEMSS189.frx":023C
      FormatStyle(4)  =   "frmEMSS189.frx":02EC
      FormatStyle(5)  =   "frmEMSS189.frx":03A0
      FormatStyle(6)  =   "frmEMSS189.frx":0478
      FormatStyle(7)  =   "frmEMSS189.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS189.frx":0550
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   7485
      Top             =   6585
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS189"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmEMSS189"
Private Const SCREEN_ID = "EMSS189"
Private Const TITLE_NAME = "สืบค้นความต้องการตามกลุ่มเครื่องจักรกล"
Private Const FilterPic = "CSV (*.csv)|*.csv|Text (*.txt)|*.txt"

Private mClsReport As clsReport
Private mErrCode As Long
Private mLock As clsLockUI
Private mCGridEx As CGridEX
Private mCArray As CgrdArray
Private mCArray_REQ As CgrdArray
Private DOHID As String

Private Const CONST_COL_COUNT = 9
Private Const CONST_COL_COUNT_REQ = 3

Private Enum COL
   ORDER_NO = 0
   EQ_TYPE_CODE
   Rent_group
   sum
End Enum

Private Enum COL_REQ
   REQ_PRIORITY_NO = 0
   REQ_PRIORITY_DESC
   Point
End Enum

'==================================== SUB PROGRAM ==============================

Private Function initGrid() As Boolean
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long
   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   Dim i As Long

   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "กลุ่มเครื่องจักรกล", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ต้องการ", 4, jgexAlignRight)
   
   If mCArray_REQ.ItemCount > 0 Then
      For i = 1 To mCArray_REQ.ItemCount
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, mCArray_REQ(i, COL_REQ.REQ_PRIORITY_NO) & ": " & mCArray_REQ(i, COL_REQ.REQ_PRIORITY_DESC), 6, jgexAlignRight)
      Next i
   End If
   
   m_TotalWidth = 30

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   grdData.Columns(COL.ORDER_NO + 1).Width = 645
   grdData.Columns(COL.EQ_TYPE_CODE + 1).Width = 1335
   grdData.Columns(COL.Rent_group + 1).Width = 2760
   grdData.Columns(COL.sum + 1).Width = 1335
   
   If mCArray_REQ.ItemCount > 0 Then
      For i = 1 To mCArray_REQ.ItemCount
         grdData.Columns(COL.sum + i + 1).Width = 1995
      Next i
   End If
 
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub ClearField()
On Error GoTo ErrHandle

   Dim obj As control
   For Each obj In Me
       If (TypeOf obj Is SmartTextBox) Then
           obj.Text = ""
       End If
       
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
      End If
      
   Next obj
   
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEx.Rebind
   End If
   
   cmdPrint.enabled = False
   cmdToFile.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateEng_id(ByRef txt As control, ByRef txtName As control, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle
Dim sName As String

   ValidateEng_id = False
   
   If Trim$(txt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txt.Text) Or Len(Trim$(txt.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadDataEng_id(txt.Text, sName) Then
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtName.Text = sName
   End If
   
   ValidateEng_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEng_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateEng_id", gErrhandler.LastErrMsg
End Function

Private Sub validateTextBoxRenderGroup(ByVal sFlagRender As Boolean)
On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
   
   If sFlagRender Then
      If Trim$(txtEngId_From.Text) <> "" And Trim$(txtEngId_To.Text) <> "" Then
         txtRentCode_From.Text = ""
         txtRentName_From.Text = ""
         txtRentCode_To.Text = ""
         txtRentName_To.Text = ""
         txtRentCode_From.enabled = False
         cmdRentGroup_From.enabled = False
         txtRentCode_To.enabled = False
         cmdRentGroup_To.enabled = False
      Else
         txtRentCode_From.enabled = True
         cmdRentGroup_From.enabled = True
         txtRentCode_To.enabled = True
         cmdRentGroup_To.enabled = True
      End If
      If Trim$(txtEngId_From.Text) = "" Then
         txtRentCode_From.enabled = False
         cmdRentGroup_From.enabled = False
         txtRentCode_To.enabled = False
         cmdRentGroup_To.enabled = False
      End If
   Else
      txtRentCode_From.enabled = True
      cmdRentGroup_From.enabled = True
      txtRentCode_To.enabled = True
      cmdRentGroup_To.enabled = True
   End If
   
BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "validateTextBoxRenderGroup")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Function ValidateRentGroup(ByRef txt As control, ByRef txtName As control, ByRef txtEquip As control, ByRef sDetail As String) As Boolean
On Error GoTo ErrHandle
Dim sName As String

   ValidateRentGroup = False
   
   If Trim$(txt.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, sDetail, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txt.Text) Or Len(Trim$(txt.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, sDetail, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not LoadDataRent_id(txt.Text, sName, txtEquip.Text) Then
      mLock.UnlockUI
      txt.SetFocus
      GoTo BEFORE_EXIT
   Else
      txtName.Text = sName
   End If
   
   ValidateRentGroup = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateRentGroup")
   Err.Raise gErrhandler.LastErrNo, "ValidateEng_id", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   Dim ENG_ID_FROM As String
   Dim ENG_ID_TO As String
   Dim ORG_ID_FROM As String
   Dim ORG_ID_TO As String
   Dim RENT_ID_FROM As String
   Dim RENT_ID_TO As String
   Dim isFromSetFocus As Boolean
   
   ENG_ID_FROM = Trim$(txtEngId_From.Text)
   ENG_ID_TO = Trim$(txtEngId_To.Text)
   ORG_ID_FROM = Trim$(mskOrgid_from.Text)
   ORG_ID_TO = Trim$(mskOrgid_To.Text)
   RENT_ID_FROM = Trim$(txtRentCode_From.Text)
   RENT_ID_TO = Trim$(txtRentCode_To.Text)
   
   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), lblYear.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboType.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Require_Condition), lblType.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      cboType.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   '******************ENG_ID***************'
   If ENG_ID_FROM <> "" Then
      If Not ValidateEng_id(txtEngId_From, txtEngName_from, lblEngId.Caption & "เริ่มต้น") Then GoTo BEFORE_EXIT
      If ENG_ID_TO = "" Then
         txtEngId_To.Text = txtEngId_From.Text
         If Not ValidateEng_id(txtEngId_To, txtEngName_to, lblEngId.Caption & "สิ้นสุด") Then GoTo BEFORE_EXIT
      End If
   End If
   If ENG_ID_TO <> "" Then
      If Not ValidateEng_id(txtEngId_To, txtEngName_to, lblEngId.Caption & "สิ้นสุด") Then GoTo BEFORE_EXIT
      If ENG_ID_FROM = "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEngId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEngId_From.SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(ENG_ID_FROM) > val(ENG_ID_TO) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblEngId.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtEngId_To.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   '******************RENT_GROUP***************'
   ENG_ID_TO = Trim$(txtEngId_To.Text)
   If RENT_ID_FROM <> "" Then
      If Not ValidateRentGroup(txtRentCode_From, txtRentName_From, txtEngId_From, "กลุ่มเครื่องจักรกลเริ่มต้น") Then: GoTo BEFORE_EXIT
      If ENG_ID_FROM = ENG_ID_TO And txtRentCode_To.Text = "" Then
         txtRentCode_To.Text = txtRentCode_From.Text
         If Not ValidateRentGroup(txtRentCode_To, txtRentName_To, txtEngId_To, "กลุ่มเครื่องจักรกลสิ้นสุด") Then: GoTo BEFORE_EXIT
      End If
   End If
   If RENT_ID_TO <> "" Then
      If Not ValidateRentGroup(txtRentCode_To, txtRentName_To, txtEngId_To, "กลุ่มเครื่องจักรกลสิ้นสุด") Then: GoTo BEFORE_EXIT
      If RENT_ID_FROM = "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRentGroup.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นก่อนรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtRentCode_From.SetFocus
         GoTo BEFORE_EXIT
      End If
      If val(RENT_ID_FROM) > val(RENT_ID_TO) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, lblRentGroup.Caption, vbNewLine & "กรุณาใส่รหัสเริ่มต้นน้อยกว่าหรือเท่ากับรหัสสิ้นสุด"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         txtRentCode_To.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   '******************ORG_ID***************'
   If Not Global_Validate_OrgCode_FromTo(mskOrgid_from, mskOrgid_To, txtOrgName_From, txtOrgName_To, False, isFromSetFocus) Then
      mLock.UnlockUI
      If isFromSetFocus Then
         If mskOrgid_from.enabled Then mskOrgid_from.SetFocus
      Else
         If mskOrgid_To.enabled Then mskOrgid_To.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtYear.Text) = "" Then
      Call GetResMsg(0, GetMsg(Require_Condition), lblYear.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtEngId_From.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboType.listindex = -1 Then
      Call GetResMsg(0, GetMsg(Require_Condition), lblType.Caption, vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtEngId_From.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
      
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function LoadDataEng_id(ByRef sEng_id As String, sName As String) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim sChek As String
   Dim sID As String
   Dim sType As String

   LoadDataEng_id = False
   
   sID = Trim$(sEng_id)

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblEngId.Caption) Then GoTo BEFORE_EXIT
   
   'Output Data
   sName = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   
   LoadDataEng_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEng_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEng_id", gErrhandler.LastErrMsg
End Function

Private Function LoadDataRent_id(ByRef sRentID As String, sRentName As String, sEquip_ID) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim sEng_id As String
   Dim sRent_group As String
   Dim sStatus As String
   Dim sOk As String
   Dim lngRowCount As Long, lngColCount As Long

Dim i As Long

   LoadDataRent_id = False

   sEng_id = Trim$(sEquip_ID)
   sRent_group = Trim$(sRentID)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEng_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_GROUP_CODE", sRent_group) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , lblRentGroup.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   sRentName = gSaSc.SASDGetValue(rcode, "RENT_GROUP_NAME")
   
   LoadDataRent_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRent_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataRent_id", gErrhandler.LastErrMsg
End Function

Private Sub MycmdOrg_idClick(ByRef txt As control, ByRef txtName As control)
On Error GoTo ErrHandle

   Dim frm As frmEMSS138
   Dim sData As String

   Set frm = New frmEMSS138
   frm.gService_Type = gOrgLevel.Department
   frm.gAmphur_Level = "Y"
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      txt.Text = Format_Org(sData)
      txtName.Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   txt.SetFocus
   Unload frm
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdOrg_idClick")
   Err.Raise gErrhandler.LastErrNo, "MycmdOrg_idClick", gErrhandler.LastErrMsg
End Sub

Private Function LoadDataOrg(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim sData As String
   Dim sDataOrg As String
   Dim aData(1) As String
   
   LoadDataOrg = False

   sDataOrg = Format_Org(txt.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT
  
   If Not CallService(gSaSc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT 'mNew_Org_id = "":

   txtName.Text = gSaSc.SASDGetValue(rcode, "ORG_NAME")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function

Private Function LoadDataType() As Boolean
On Error GoTo ErrHandle

   cboType.AddItem "เพิ่มเติม"
   cboType.AddItem "ทดแทน"
   cboType.AddItem "ทั้งหมด"

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataType")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim RowCount_REQ As Long
   Dim sData As String
   Dim pData_REQ(CONST_COL_COUNT_REQ) As String
   Dim pData() As String
   Dim i As Long
   Dim j As Long
   Dim k As Long
   Dim n As Long
   Dim ColIndex As Long
   Dim inx As Long
   Dim num As Long
   Dim runNumber As Long
   Dim runnum As Long
   Dim Index As Long
   Dim inxClearR As Long
   Dim inxClearC As Long
   Dim tmpData(9) As String
   Dim tmpArr(5, 9) As String
   
   Dim RentGroup_Code As String
   Dim RentGroup_Name As String
   Dim sum As Long
   Dim Qty As String
   Dim Reg_NO As String
   Dim Flag_EQ_Code As String
   Dim Flag_RentGroup_Code As String
   Dim TmpCol As String
   Dim ColCode As String
   Dim ColName As String
   Dim EQ_Type_From As String
   Dim EQ_Type_To As String
   Dim RentGroup_From As String
   Dim RentGroup_To As String
   Dim ORG_From As String
   Dim ORG_To As String
   Dim Year As String
   Dim Typ As String

   'ข้อมูลสำหรับเก็บลง pipe
   Dim out_REQ_PRIORITY_NO As String
   Dim out_REQ_PRIORITY_DESC As String
   Dim out_POINT As String
 
   Dim out_EQ_TYPE_CODE As String
   Dim out_RENT_GROUP_CODE As String
   Dim out_RENT_GROUP_NAME As String
   Dim out_QTY As String
   Dim out_REQ_PRIORITY_NO_F As String
   
   'ตัวเลขบอกลำดับข้อมูลบน pipe
   Dim lng_REQ_PRIORITY_NO As Long
   Dim lng_REQ_PRIORITY_DESC As Long
   Dim lng_POINT As Long
 
   Dim lng_EQ_TYPE_CODE As Long
   Dim lng_RENT_GROUP_CODE As Long
   Dim lng_RENT_GROUP_NAME As Long
   Dim lng_QTY As Long
   Dim lng_REQ_PRIORITY_NO_F As Long
   Dim blnEOF As Boolean

   LoadData = False

   Call mCArray_REQ.init(CONST_COL_COUNT_REQ)
   mCArray.Clear
   mCArray_REQ.Clear
   mCGridEx.Rebind

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then
      GoTo BEFORE_EXIT
   End If

   EQ_Type_From = Trim$(txtEngId_From.Text)
   EQ_Type_To = Trim$(txtEngId_To.Text)

   RentGroup_From = Trim$(txtRentCode_From.Text)
   RentGroup_To = Trim$(txtRentCode_To.Text)

   If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then
      ORG_From = Format_Org(Trim$(mskOrgid_from.Text), False)
   End If
   If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then
      ORG_To = Format_Org(Trim$(mskOrgid_To.Text), False)
   End If

   Year = Trim$(txtYear.Text)

   If cboType.listindex <> -1 Then
      Typ = cboType.listindex + 1
   End If
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", Year) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_EQ_TYPE_CODE", EQ_Type_From) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_EQ_TYPE_CODE", EQ_Type_To) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_RENT_GROUP_CODE", RentGroup_From) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_RENT_GROUP_CODE", RentGroup_To) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_ORG_CODE", ORG_From) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_ORG_CODE", ORG_To) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", Typ) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "E1_SrhRequest", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   out_REQ_PRIORITY_NO = SASDGetValue(gSaSc, rcode, "REQ_PRIORITY_NO")
   out_REQ_PRIORITY_DESC = SASDGetValue(gSaSc, rcode, "REQ_PRIORITY_DESC")
   out_POINT = SASDGetValue(gSaSc, rcode, "POINT")
   
   out_EQ_TYPE_CODE = SASDGetValue(gSaSc, rcode, "EQ_TYPE_CODE")
   out_RENT_GROUP_CODE = SASDGetValue(gSaSc, rcode, "RENT_GROUP_CODE")
   out_RENT_GROUP_NAME = SASDGetValue(gSaSc, rcode, "RENT_GROUP_NAME")
   out_QTY = SASDGetValue(gSaSc, rcode, "QTY")
   out_REQ_PRIORITY_NO_F = SASDGetValue(gSaSc, rcode, "REQ_PRIORITY_NO2")
   
   RowCount_REQ = val(SASDGetValue(gSaSc, rcode, "REQ_PRIORITY_NO_CNT"))
   Rowcount = val(SASDGetValue(gSaSc, rcode, "RECORD_COUNT"))
   
   lng_REQ_PRIORITY_NO = 1
   lng_REQ_PRIORITY_DESC = 1
   lng_POINT = 1
   lng_EQ_TYPE_CODE = 1
   lng_RENT_GROUP_CODE = 1
   lng_RENT_GROUP_NAME = 1
   lng_QTY = 1
   lng_REQ_PRIORITY_NO_F = 1
   
   For i = 0 To RowCount_REQ - 1
   
      pData_REQ(COL_REQ.REQ_PRIORITY_NO) = Trim$(GetParam(out_REQ_PRIORITY_NO, lng_REQ_PRIORITY_NO, blnEOF))
      pData_REQ(COL_REQ.REQ_PRIORITY_DESC) = Trim$(GetParam(out_REQ_PRIORITY_DESC, lng_REQ_PRIORITY_DESC, blnEOF))
      pData_REQ(COL_REQ.Point) = Trim$(GetParam(out_POINT, lng_POINT, blnEOF))

      mCArray_REQ.Add pData_REQ
      
   Next i
   
   
   Call initGrid
   
   Flag_EQ_Code = ""
   Flag_RentGroup_Code = ""
   sum = 0
   
   If Rowcount = 0 Then
      mCArray_REQ.Clear
   End If
   
   For j = 0 To Rowcount - 1
      ReDim pData(0 To CONST_COL_COUNT) As String
      pData(COL.ORDER_NO) = j + 1
      pData(COL.EQ_TYPE_CODE) = Trim$(GetParam(out_EQ_TYPE_CODE, lng_EQ_TYPE_CODE, blnEOF))
      RentGroup_Code = Trim$(GetParam(out_RENT_GROUP_CODE, lng_RENT_GROUP_CODE, blnEOF))
      RentGroup_Name = Trim$(GetParam(out_RENT_GROUP_NAME, lng_RENT_GROUP_NAME, blnEOF))
      pData(COL.Rent_group) = RentGroup_Code & " " & RentGroup_Name
      Qty = Trim$(GetParam(out_QTY, lng_QTY, blnEOF))
      Reg_NO = Trim$(GetParam(out_REQ_PRIORITY_NO_F, lng_REQ_PRIORITY_NO_F, blnEOF))
     
      pData(COL.sum + val(Reg_NO)) = Format_Number(Qty, 0)
      
      If j > 0 Then
         If pData(COL.Rent_group) = mCArray(mCArray.ItemCount, COL.Rent_group) Then
            mCArray(mCArray.ItemCount, COL.sum + val(Reg_NO)) = Format_Number(Qty, 0)
         Else
            Call FillNullColumn
            mCArray.Add pData
         End If
      Else
         mCArray.Add pData
      End If
    
   Next j
   
   If Rowcount > 0 Then Call FillNullColumn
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
Private Function FillNullColumn()
On Error GoTo ErrHandle
Dim i As Long
Dim sum As Long
   sum = 0
   For i = 1 To CONST_COL_COUNT - COL.sum - 1
      If mCArray(mCArray.ItemCount, COL.sum + val(i)) = "" Then mCArray(mCArray.ItemCount, COL.sum + val(i)) = "0"
      sum = sum + mCArray(mCArray.ItemCount, COL.sum + val(i))
   Next i
   mCArray(mCArray.ItemCount, COL.sum) = Format_Number(sum, 0)
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillNullColumn")
   Err.Raise gErrhandler.LastErrNo, "FillNullColumn", gErrhandler.LastErrMsg
End Function

Private Sub SelectFile()
On Error GoTo ErrHandle

   Dim PathName As String

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName
   
   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      cmdToFile.enabled = False
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   Call ClearField
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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
   Set mCArray_REQ = New CgrdArray

   Call InitForm_Style(Me, True, True)
   Call initGrid
   Call LoadDataType
   
   txtRentCode_From.enabled = False
   cmdRentGroup_From.enabled = False
   txtRentCode_To.enabled = False
   cmdRentGroup_To.enabled = False
   
   mskOrgid_from.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName_From.Text = gUser.Org_Name
   txtYear.Text = gUser.Default_Budget_Year

BEFORE_EXIT: mskOrgid_from.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName_From.Text = gUser.Org_Name
   txtYear.Text = gUser.Default_Budget_Year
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

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
   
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
   Set mCArray_REQ = Nothing
   Set frmEMSS189 = Nothing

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

'======================================= BUTTON ================================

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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearField

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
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

   Screen.MousePointer = vbHourglass
   
   If Not ValidateData Then
      mCArray.Clear
      mCGridEx.Rebind
      GoTo BEFORE_EXIT:
   End If
   
   If Not LoadData Then
      mCArray.Clear
      mCGridEx.Rebind
      cmdPrint.enabled = True 'just for print
      cmdToFile.enabled = False
      chkToFile.value = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      Frame3.enabled = False
   Else
      cmdPrint.enabled = True
      cmdToFile.enabled = False
      chkToFile.value = False
      txtToFile.Text = ""
      txtToFile.Locked = True
      Frame3.enabled = True
      mLock.UnlockUI
      grdData.SetFocus
      
      Dim Data(CONST_COL_COUNT) As String
      Dim ColIndex As Long
   
      For ColIndex = 1 To grdData.Columns.count
         Data(ColIndex - 1) = grdData.Columns(ColIndex).Caption
      Next ColIndex
      mCArray.Add Data
   End If

BEFORE_EXIT:
   Screen.MousePointer = vbDefault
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

'======================================= LOOKUP ================================

Private Sub mskNum_id_Change()
On Error GoTo ErrHandle

   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskNum_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_from_Change()
On Error GoTo ErrHandle

   txtOrgName_From.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgid_from_GotFocus()
On Error GoTo ErrHandle

   If Trim$(mskOrgid_from.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid_from)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_from_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgid_from = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid_from, , "ศูนย์เครื่องจักรกลต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_from, txtOrgName_From, "ศูนย์เครื่องจักรกลต้นสังกัดเริ่มต้น") Then mLock.UnlockUI: mskOrgid_from.SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_from_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgid_From_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(mskOrgid_from, txtOrgName_From)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_Change()
On Error GoTo ErrHandle

   txtOrgName_To.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_GotFocus()
On Error GoTo ErrHandle

   If Trim$(mskOrgid_To.Text) <> gConstOrgFormat Then Call SetHighLightMaskEdBox(mskOrgid_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MskOrgid_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskOrgid_To = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgid_To, , "ศูนย์เครื่องจักรกลต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgid_To, txtOrgName_To, "ศูนย์เครื่องจักรกลต้นสังกัดสิ้นสุด") Then mLock.UnlockUI: mskOrgid_To.SetFocus: GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "MskOrgid_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrgid_To_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call MycmdOrg_idClick(mskOrgid_To, txtOrgName_To)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgid_To_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_Change()
On Error GoTo ErrHandle

   txtEngName_from.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
   If Trim$(txtEngId_From.Text) <> "" Then
      Call validateTextBoxRenderGroup(False)
   Else
      txtRentCode_From.Text = ""
      txtRentCode_To.Text = ""
      Call validateTextBoxRenderGroup(True)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_From_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEngId_From)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_From_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEngId_From.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEng_id(txtEngId_From, txtEngName_from, "รหัสเครื่องจักรเริ่มต้น") Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_From_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEngId_From.Text = frm.gId
         txtEngName_from.Text = frm.gDesc
      End If
      Unload frm
   Else
      Unload frm
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_Change()
On Error GoTo ErrHandle

   txtEngName_to.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False
   
   If Trim$(txtEngId_To.Text) <> "" Then
      If Trim$(txtEngId_From.Text) = Trim$(txtEngId_To.Text) Then
         Call validateTextBoxRenderGroup(False)
      Else
         Call validateTextBoxRenderGroup(True)
      End If
   Else
      Call validateTextBoxRenderGroup(True)
   End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtEngId_To)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEngId_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEngid_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEngId_To.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEng_id(txtEngId_To, txtEngName_to, "รหัสเครื่องจักรสิ้นสุด") Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEngid_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdIn_id_to_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Screen.MousePointer = vbHourglass
   Set frm = New frmEMSS129
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEngId_To.Text = frm.gId
         txtEngName_to.Text = frm.gDesc
      End If
      Unload frm
   Else
      Unload frm
   End If
   
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdIn_id_to_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_From_Change()
On Error GoTo ErrHandle

   txtRentName_From.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_From_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_From_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRentCode_From)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_From_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_From_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtRentCode_From.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      
      If Not ValidateEng_id(txtEngId_From, txtEngName_from, "รหัสเครื่องจักรเริ่มต้น") Then
         txtRentCode_From.Text = ""
         txtRentName_From.Text = ""
         GoTo BEFORE_EXIT
      End If
      If Not ValidateRentGroup(txtRentCode_From, txtRentName_From, txtEngId_From, "กลุ่มเครื่องจักรกลเริ่มต้น") Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_From_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentGroup_From_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sData As String
   Dim frm As frmEMSS228
   Set frm = New frmEMSS228
   
   If Not ValidateEng_id(txtEngId_From, txtEngName_from, "รหัสเครื่องจักรเริ่มต้น") Then
      txtRentCode_From.Text = ""
      txtRentName_From.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   frm.EQ_TYPE_CODE = Trim$(txtEngId_From.Text)
   Load frm
   
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtRentCode_From.Text = frm.RENT_GROUP_CODE
         txtRentName_From.Text = frm.RENT_GROUP_NAME
         If Not ValidateRentGroup(txtRentCode_From, txtRentName_From, txtEngId_From, "กลุ่มเครื่องจักรกลเริ่มต้น") Then: GoTo BEFORE_EXIT
      End If
   End If
   
   mLock.UnlockUI: If txtRentCode_From.enabled Then txtRentCode_From.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentGroup_From_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_To_Change()
On Error GoTo ErrHandle

   txtRentName_To.Text = ""
   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.enabled = False
   chkToFile.value = False
   txtToFile.Text = ""
   txtToFile.Locked = True
   Frame3.enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_To_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_To_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRentCode_To)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_To_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRentCode_To_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtRentCode_To.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      
      If Not ValidateEng_id(txtEngId_To, txtEngName_to, "รหัสเครื่องจักรสิ้นสุด") Then
         txtRentCode_To.Text = ""
         txtRentName_To.Text = ""
         GoTo BEFORE_EXIT
      End If
      If Not ValidateRentGroup(txtRentCode_To, txtRentName_To, txtEngId_To, "กลุ่มเครื่องจักรกลสิ้นสุด") Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRentCode_To_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRentGroup_To_Click()
On Error GoTo ErrHandle

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim sData As String
   Dim frm As frmEMSS228
   Set frm = New frmEMSS228
   
   If Not ValidateEng_id(txtEngId_To, txtEngName_to, "รหัสเครื่องจักรสิ้นสุด") Then
      txtRentCode_To.Text = ""
      txtRentName_To.Text = ""
      GoTo BEFORE_EXIT
   End If
   
   frm.EQ_TYPE_CODE = Trim$(txtEngId_To.Text)
   Load frm
   
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtRentCode_To.Text = frm.RENT_GROUP_CODE
         txtRentName_To.Text = frm.RENT_GROUP_NAME
         If Not ValidateRentGroup(txtRentCode_To, txtRentName_To, txtEngId_To, "กลุ่มเครื่องจักรกลสิ้นสุด") Then: GoTo BEFORE_EXIT
      End If
   End If
   
   mLock.UnlockUI: If txtRentCode_To.enabled Then txtRentCode_To.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRentGroup_To_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'======================================= FILE ================================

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

   Dim Errcode As Long

'#############  Load Form Preview ################
   Load frmPreview

   Set mClsReport = New clsRptEMSS189

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = mCArray
   
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

'############# Preview Report ################
   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not mClsReport Is Nothing Then Set mClsReport = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
