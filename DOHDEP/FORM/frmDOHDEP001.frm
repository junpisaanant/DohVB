VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Object = "{ECBB8835-E5F8-4390-8050-FEE2F1C6CB85}#1.0#0"; "SNC35.dll"
Begin VB.Form frmDOHDEP001 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "กำหนดวันและเวลาในการส่งข้อมูล"
   ClientHeight    =   9405
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14685
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9405
   ScaleWidth      =   14685
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   390
      Left            =   405
      TabIndex        =   5
      Top             =   7665
      Width           =   11070
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "จัดเก็บ"
         Height          =   360
         Index           =   0
         Left            =   0
         MaskColor       =   &H80000012&
         TabIndex        =   7
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "หน้าหลัก"
         Height          =   360
         HelpContextID   =   1
         Index           =   1
         Left            =   9840
         MaskColor       =   &H80000012&
         TabIndex        =   6
         Top             =   30
         WhatsThisHelpID =   1
         Width           =   1170
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   915
      Left            =   360
      Picture         =   "frmDOHDEP001.frx":0000
      ScaleHeight     =   915
      ScaleWidth      =   6420
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   150
      Width           =   6420
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "กำหนดวันและเวลาในการส่งข้อมูล"
         BeginProperty Font 
            Name            =   "CordiaUPC"
            Size            =   21.75
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         Left            =   1065
         TabIndex        =   1
         Top             =   270
         Width           =   4500
      End
   End
   Begin SmartUI.SUIFrame SUIFrame2 
      Height          =   2940
      Left            =   405
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   4635
      Width           =   11025
      _ExtentX        =   19447
      _ExtentY        =   5186
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   "รายละเอียด"
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   0
      bordercolor1    =   4210752
      bordercolor2    =   8421504
      bordercolor3    =   14737632
      backcolor       =   16777215
      backstyle       =   1
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "แก้ไขรายการ"
         Height          =   360
         Index           =   2
         Left            =   9750
         MaskColor       =   &H80000012&
         TabIndex        =   33
         Top             =   2460
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CheckBox chk23 
         BackColor       =   &H00FFFFFF&
         Caption         =   "23.00"
         Height          =   375
         Left            =   9375
         TabIndex        =   32
         Top             =   1890
         Width           =   1035
      End
      Begin VB.CheckBox chk22 
         BackColor       =   &H00FFFFFF&
         Caption         =   "22.00"
         Height          =   375
         Left            =   8205
         TabIndex        =   31
         Top             =   1890
         Width           =   1035
      End
      Begin VB.CheckBox chk21 
         BackColor       =   &H00FFFFFF&
         Caption         =   "21.00"
         Height          =   375
         Left            =   7035
         TabIndex        =   30
         Top             =   1890
         Width           =   1035
      End
      Begin VB.CheckBox chk20 
         BackColor       =   &H00FFFFFF&
         Caption         =   "20.00"
         Height          =   375
         Left            =   5865
         TabIndex        =   29
         Top             =   1890
         Width           =   1035
      End
      Begin VB.CheckBox chk19 
         BackColor       =   &H00FFFFFF&
         Caption         =   "19.00"
         Height          =   375
         Left            =   4695
         TabIndex        =   28
         Top             =   1890
         Width           =   1035
      End
      Begin VB.CheckBox chk18 
         BackColor       =   &H00FFFFFF&
         Caption         =   "18.00"
         Height          =   375
         Left            =   3525
         TabIndex        =   27
         Top             =   1890
         Width           =   1035
      End
      Begin VB.CheckBox chk17 
         BackColor       =   &H00FFFFFF&
         Caption         =   "17.00"
         Height          =   375
         Left            =   2355
         TabIndex        =   26
         Top             =   1890
         Width           =   1035
      End
      Begin VB.CheckBox chk16 
         BackColor       =   &H00FFFFFF&
         Caption         =   "16.00"
         Height          =   375
         Left            =   1170
         TabIndex        =   25
         Top             =   1890
         Width           =   1035
      End
      Begin VB.CheckBox chk15 
         BackColor       =   &H00FFFFFF&
         Caption         =   "15.00"
         Height          =   375
         Left            =   9375
         TabIndex        =   24
         Top             =   1350
         Width           =   1035
      End
      Begin VB.CheckBox chk14 
         BackColor       =   &H00FFFFFF&
         Caption         =   "14.00"
         Height          =   375
         Left            =   8205
         TabIndex        =   23
         Top             =   1350
         Width           =   1035
      End
      Begin VB.CheckBox chk13 
         BackColor       =   &H00FFFFFF&
         Caption         =   "13.00"
         Height          =   375
         Left            =   7035
         TabIndex        =   22
         Top             =   1350
         Width           =   1035
      End
      Begin VB.CheckBox chk12 
         BackColor       =   &H00FFFFFF&
         Caption         =   "12.00"
         Height          =   375
         Left            =   5865
         TabIndex        =   21
         Top             =   1350
         Width           =   1035
      End
      Begin VB.CheckBox chk11 
         BackColor       =   &H00FFFFFF&
         Caption         =   "11.00"
         Height          =   375
         Left            =   4695
         TabIndex        =   20
         Top             =   1350
         Width           =   1035
      End
      Begin VB.CheckBox chk10 
         BackColor       =   &H00FFFFFF&
         Caption         =   "10.00"
         Height          =   375
         Left            =   3525
         TabIndex        =   19
         Top             =   1350
         Width           =   1035
      End
      Begin VB.CheckBox chk09 
         BackColor       =   &H00FFFFFF&
         Caption         =   "09.00"
         Height          =   375
         Left            =   2355
         TabIndex        =   18
         Top             =   1350
         Width           =   1035
      End
      Begin VB.CheckBox chk08 
         BackColor       =   &H00FFFFFF&
         Caption         =   "08.00"
         Height          =   375
         Left            =   1170
         TabIndex        =   17
         Top             =   1350
         Width           =   1035
      End
      Begin VB.CheckBox chk07 
         BackColor       =   &H00FFFFFF&
         Caption         =   "07.00"
         Height          =   375
         Left            =   9360
         TabIndex        =   16
         Top             =   780
         Width           =   1035
      End
      Begin VB.CheckBox chk06 
         BackColor       =   &H00FFFFFF&
         Caption         =   "06.00"
         Height          =   375
         Left            =   8190
         TabIndex        =   15
         Top             =   780
         Width           =   1035
      End
      Begin VB.CheckBox chk05 
         BackColor       =   &H00FFFFFF&
         Caption         =   "05.00"
         Height          =   375
         Left            =   7020
         TabIndex        =   14
         Top             =   780
         Width           =   1035
      End
      Begin VB.CheckBox chk04 
         BackColor       =   &H00FFFFFF&
         Caption         =   "04.00"
         Height          =   375
         Left            =   5850
         TabIndex        =   13
         Top             =   780
         Width           =   1035
      End
      Begin VB.CheckBox chk03 
         BackColor       =   &H00FFFFFF&
         Caption         =   "03.00"
         Height          =   375
         Left            =   4680
         TabIndex        =   12
         Top             =   780
         Width           =   1035
      End
      Begin VB.CheckBox chk02 
         BackColor       =   &H00FFFFFF&
         Caption         =   "02.00"
         Height          =   375
         Left            =   3510
         TabIndex        =   11
         Top             =   780
         Width           =   1035
      End
      Begin VB.CheckBox chk01 
         BackColor       =   &H00FFFFFF&
         Caption         =   "01.00"
         Height          =   375
         Left            =   2340
         TabIndex        =   10
         Top             =   780
         Width           =   1035
      End
      Begin VB.CheckBox chk00 
         BackColor       =   &H00FFFFFF&
         Caption         =   "00.00"
         Height          =   375
         Left            =   1170
         TabIndex        =   9
         Top             =   780
         Width           =   1035
      End
      Begin SmartUI.SUITextCtrl txtDay 
         Height          =   345
         Left            =   150
         TabIndex        =   3
         Top             =   300
         Width           =   1750
         _ExtentX        =   3096
         _ExtentY        =   609
         enabled         =   "False"
         maxlength       =   "15"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "500"
         caption         =   "วัน :"
         captioncolor    =   -2147483640
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtRow 
         Height          =   345
         Left            =   8640
         TabIndex        =   34
         Top             =   2460
         Visible         =   0   'False
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   609
         enabled         =   "False"
         maxlength       =   "10"
         inputstyle      =   "2"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "500"
         caption         =   "Row :"
         captioncolor    =   -2147483640
         backcolor       =   16777215
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   3165
      Left            =   405
      TabIndex        =   4
      Top             =   1350
      Width           =   11025
      _ExtentX        =   19447
      _ExtentY        =   5583
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      ContScroll      =   -1  'True
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   2
      Column(1)       =   "frmDOHDEP001.frx":2A74
      Column(2)       =   "frmDOHDEP001.frx":2B3C
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmDOHDEP001.frx":2BE0
      FormatStyle(2)  =   "frmDOHDEP001.frx":2C9C
      FormatStyle(3)  =   "frmDOHDEP001.frx":2DF8
      FormatStyle(4)  =   "frmDOHDEP001.frx":2EA8
      FormatStyle(5)  =   "frmDOHDEP001.frx":2F5C
      FormatStyle(6)  =   "frmDOHDEP001.frx":3034
      ImageCount      =   0
      PrinterProperties=   "frmDOHDEP001.frx":30EC
   End
   Begin SNC35LibCtl.SNC3_5 SNC3_51 
      Left            =   7470
      OleObjectBlob   =   "frmDOHDEP001.frx":32C4
      Top             =   750
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "กำหนดวันและเวลาในการส่งข้อมูล"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   0
      Left            =   405
      TabIndex        =   8
      Top             =   1125
      Width           =   2520
   End
End
Attribute VB_Name = "frmDOHDEP001"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME$ = "frmDOHDEP001"
Private Const OBJECT_CODE$ = "DEPS002"
Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCArrayExport As CgrdArray
Private mCGridEx As CGridEX
Private tsmFile As TextStream
Private mFormatFileType1 As String
Private mFormatFileType2 As String
Private FLAG_HOUR_00 As Boolean
Private FLAG_HOUR_01 As Boolean
Private FLAG_HOUR_02 As Boolean
Private FLAG_HOUR_03 As Boolean
Private FLAG_HOUR_04 As Boolean
Private FLAG_HOUR_05 As Boolean
Private FLAG_HOUR_06 As Boolean
Private FLAG_HOUR_07 As Boolean
Private FLAG_HOUR_08 As Boolean
Private FLAG_HOUR_09 As Boolean
Private FLAG_HOUR_10 As Boolean
Private FLAG_HOUR_11 As Boolean
Private FLAG_HOUR_12 As Boolean
Private FLAG_HOUR_13 As Boolean
Private FLAG_HOUR_14 As Boolean
Private FLAG_HOUR_15 As Boolean
Private FLAG_HOUR_16 As Boolean
Private FLAG_HOUR_17 As Boolean
Private FLAG_HOUR_18 As Boolean
Private FLAG_HOUR_19 As Boolean
Private FLAG_HOUR_20 As Boolean
Private FLAG_HOUR_21 As Boolean
Private FLAG_HOUR_22 As Boolean
Private FLAG_HOUR_23 As Boolean
Private Enum COL_GRID
   PK = 0
   Weekday 'แสดงวันที่
   HOUR_00 '00:00
   HOUR_01 '01:00
   HOUR_02 '02:00
   HOUR_03 '03:00
   HOUR_04 '04:00
   HOUR_05 '05:00
   HOUR_06 '06:00
   HOUR_07 '07:00
   HOUR_08 '08:00
   HOUR_09 '09:00
   HOUR_10 '10:00
   HOUR_11 '11:00
   HOUR_12 '12:00
   HOUR_13 '13:00
   HOUR_14 '14:00
   HOUR_15 '15:00
   HOUR_16 '16:00
   HOUR_17 '17:00
   HOUR_18 '18:00
   HOUR_19 '19:00
   HOUR_20 '20:00
   HOUR_21 '21:00
   HOUR_22 '22:00
   HOUR_23 '23:00
   Short
   COL_COUNT
End Enum
Private m_Data(0 To COL_GRID.COL_COUNT - 1) As String
Private Const CONST_DIS_MONDAY = "วันจันทร์"
Private Const CONST_DIS_TUESDAY = "วันอังคาร"
Private Const CONST_DIS_WEDNESDAY = "วันพุธ"
Private Const CONST_DIS_THUESDAY = "วันพฤหัสบดี"
Private Const CONST_DIS_FRIDAY = "วันศุกร์"
Private Const CONST_DIS_SATURDAY = "วันเสาร์"
Private Const CONST_DIS_SUNDAY = "วันอาทิตย์"
Private Const CONST_SH_DIS_MONDAY = "MON"
Private Const CONST_SH_DIS_TUESDAY = "TUE"
Private Const CONST_SH_DIS_WEDNESDAY = "WED"
Private Const CONST_SH_DIS_THUESDAY = "THU"
Private Const CONST_SH_DIS_FRIDAY = "FRI"
Private Const CONST_SH_DIS_SATURDAY = "SAT"
Private Const CONST_SH_DIS_SUNDAY = "SUN"
Private Const CONST_MEM_MONDAY = 1
Private Const CONST_MEM_TUESDAY = 2
Private Const CONST_MEM_WEDNESDAY = 3
Private Const CONST_MEM_THUESDAY = 4
Private Const CONST_MEM_FRIDAY = 5
Private Const CONST_MEM_SATURDAY = 6
Private Const CONST_MEM_SUNDAY = 7
Private Const CONST_Y = "Y"
Private Const CONST_N = "N"
Private FileOk As Boolean

Public Property Get ObjCode()
On Error GoTo ErrHandle
   ObjCode = OBJECT_CODE
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ObjCode")
   Err.Raise gErrhandler.LastErrNo, "PropGet_ObjCode", gErrhandler.LastErrMsg
End Property

Private Sub Init_Control()
On Error GoTo ErrHandle
Dim col As JSColumn
   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = False
   GridEX1.Columns.Clear
   Set col = GridEX1.Columns.Add("", jgexText, jgexEditTextBox)
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   col.Visible = False
   Set col = GridEX1.Columns.Add("วัน", jgexText, jgexEditTextBox)
   col.Width = 1500
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   Set col = GridEX1.Columns.Add("00:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("01:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("02:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("03:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("04:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("05:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("06:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("07:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("08:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("09:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("10:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("11:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("12:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("13:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("14:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("15:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("16:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("17:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("18:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("19:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("20:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("21:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("22:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("23:00", jgexCheckBox, jgexEditCheckBox)
   col.Width = 300
   col.HeaderAlignment = jgexAlignCenter
   Set mCArray = New CgrdArray
   mCArray.Init COL_GRID.COL_COUNT
   Set mCGridEx = New CGridEX
   Call mCGridEx.InitObject(GridEX1, mCArray, , True)
   Theme_SetGrid mCGridEx
   mCGridEx.Rebind
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Control")
   Err.Raise gErrhandler.LastErrNo, "Init_Control", gErrhandler.LastErrMsg
End Sub

Private Sub ExportFile()
On Error GoTo ErrHandle
Dim pColumn() As String
Dim FileName As String
ReDim pColumn(7) As String
FileName = App.path & "/deploywindow.txt"
   Call CreateFile(FileName)
   If tsmFile Is Nothing Then
      ShowMsg "ไม่สามารถสร้างไฟล์ได้", vbExclamation, ""
      GoTo BeforeExit
   Else
      Call SetFileType(FileName)
      Call WriteFile(tsmFile, pColumn(), mCArrayExport)
   End If
BeforeExit:
   If Not tsmFile Is Nothing Then
      tsmFile.Close
      Set tsmFile = Nothing
   End If
   Exit Sub
ErrHandle:
   MsgBox Err.Description & "(" & FileName & ")", vbCritical
   If Not tsmFile Is Nothing Then
      tsmFile.Close
      Set tsmFile = Nothing
   End If
End Sub

Private Sub CreateFile(Optional ByVal strFileName As String)
   On Error GoTo ErrHandle
   Dim fGet As File
   Dim fsoFile As FileSystemObject
   Dim pPath() As String
   Dim i As Long
   Dim path As String
   pPath = Split(strFileName, "\")
   If UBound(pPath()) > 1 Then
      path = pPath(0)
      For i = 1 To UBound(pPath) - 1 'ไม่รวมพวก C:\ และไม่นับชื่อไฟล์
         path = path & "\" & pPath(i)
         If Len(Dir$(path, vbDirectory)) = 0 Then
            Call MkDir(path)
         End If
      Next i
   End If
   Set fsoFile = New FileSystemObject
   If fsoFile.FileExists(strFileName) Then              ' If this File exists
      Set fGet = fsoFile.GetFile(strFileName)        ' Get the file's information
      If fGet.Attributes And ReadOnly Then                 ' If this file is readonly
         fGet.Attributes = fGet.Attributes - ReadOnly
      End If
   Else
   End If
   Set tsmFile = fsoFile.CreateTextFile(strFileName, True, False)
BeforeExit:
   Set fGet = Nothing
   Set fsoFile = Nothing
   Exit Sub
ErrHandle:
   MsgBox Err.Description & "(" & strFileName & ")", vbCritical
   Set fsoFile = Nothing
   Set fGet = Nothing
End Sub

Private Function WriteFile(tsmFile As TextStream, pColumn() As String, pData As CgrdArray) As Boolean
   On Error GoTo ErrHandle
      If Not tsmFile Is Nothing Then
         Dim i As Long
         Dim j As Long
         Dim k As Long
         Dim strprintH As String
         Dim strprintD As String
'         For i = 0 To UBound(pColumn)
'
'            If pColumn(i) <> "" Then
'               strprintH = strprintH & mFormatFileType2 & pColumn(i) & mFormatFileType2 & mFormatFileType1
'            End If
'
'         Next i
'
'         Call tsmFile.WriteLine(strprintH)
         For j = 1 To pData.ItemCount
            strprintD = ""
            For k = 0 To pData.ColumnCount - 1
               strprintD = strprintD & mFormatFileType2 & pData(j, k) & mFormatFileType2 & mFormatFileType1
            Next k
            Call tsmFile.Write(strprintD & vbLf)
         Next j
      End If
BeforeExit:
   Exit Function
ErrHandle:
   MsgBox Err.Description & "(" & "ไม่สามารถเขียนไฟล์ได้" & ")", vbCritical
End Function

Private Sub SetFileType(pFileName As String)
   Dim mFileType As String
   mFileType = Mid$(pFileName, InStrRev(pFileName, ".") + 1, Len(pFileName))
   
   If mFileType = "csv" Or mFileType = "CSV" Then
      mFormatFileType1 = ","
      mFormatFileType2 = """"
   ElseIf mFileType = "txt" Or mFileType = "TXT" Then
      mFormatFileType1 = "|"
      mFormatFileType2 = ""
   End If
   
End Sub
Private Sub DEP_UpdSchedule()
On Error GoTo ErrHandle
   Dim ErrMsg As String
   Dim s As String
   Dim row As Long, col As Long, i As Long

   row = GridEX1.RowCount

   If row = 0 Then
      ShowMsg MSG_ORG_ERR_0052, vbInformation, g_SASC.fmtDBErrMsg
      Exit Sub
   End If
   
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then GoTo DISPLAY_ERR
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then GoTo DISPLAY_ERR
   If Not SASC_AddValue("RECORD_COUNT", row & "", ErrMsg) Then GoTo DISPLAY_ERR
   
   For i = 0 To row - 1
       'Validate Data
       
      If Not Validate_Data(i + 1, ErrMsg, col) Then
         ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
         mLock.UnlockUI
         mCGridEx.PromptForEdit row, col
         Exit Sub
      End If
      
      If Not SASC_AddValue("WEEKDAY", mCArray(i + 1, COL_GRID.PK), ErrMsg, i) Then GoTo DISPLAY_ERR
      
      If mCArray(i + 1, COL_GRID.HOUR_00) = 1 Then
         If Not SASC_AddValue("HOUR_00", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_00) = 0 Then
         If Not SASC_AddValue("HOUR_00", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_00", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_01) = 1 Then
         If Not SASC_AddValue("HOUR_01", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_01) = 0 Then
         If Not SASC_AddValue("HOUR_01", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_01", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_02) = 1 Then
         If Not SASC_AddValue("HOUR_02", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_02) = 0 Then
         If Not SASC_AddValue("HOUR_02", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_02", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_03) = 1 Then
         If Not SASC_AddValue("HOUR_03", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_03) = 0 Then
         If Not SASC_AddValue("HOUR_03", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_03", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_04) = 1 Then
         If Not SASC_AddValue("HOUR_04", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_04) = 0 Then
         If Not SASC_AddValue("HOUR_04", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_04", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_05) = 1 Then
         If Not SASC_AddValue("HOUR_05", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_05) = 0 Then
         If Not SASC_AddValue("HOUR_05", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_05", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_06) = 1 Then
         If Not SASC_AddValue("HOUR_06", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_06) = 0 Then
         If Not SASC_AddValue("HOUR_06", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_06", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_07) = 1 Then
         If Not SASC_AddValue("HOUR_07", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_07) = 0 Then
         If Not SASC_AddValue("HOUR_07", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_07", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_08) = 1 Then
         If Not SASC_AddValue("HOUR_08", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_08) = 0 Then
         If Not SASC_AddValue("HOUR_08", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_08", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_09) = 1 Then
         If Not SASC_AddValue("HOUR_09", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_09) = 0 Then
         If Not SASC_AddValue("HOUR_09", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_09", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_10) = 1 Then
         If Not SASC_AddValue("HOUR_10", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_10) = 0 Then
         If Not SASC_AddValue("HOUR_10", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_10", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_11) = 1 Then
         If Not SASC_AddValue("HOUR_11", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_11) = 0 Then
         If Not SASC_AddValue("HOUR_11", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_11", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_12) = 1 Then
         If Not SASC_AddValue("HOUR_12", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_12) = 0 Then
         If Not SASC_AddValue("HOUR_12", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_12", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_13) = 1 Then
         If Not SASC_AddValue("HOUR_13", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_13) = 0 Then
         If Not SASC_AddValue("HOUR_13", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_13", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_14) = 1 Then
         If Not SASC_AddValue("HOUR_14", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_14) = 0 Then
         If Not SASC_AddValue("HOUR_14", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_14", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_15) = 1 Then
         If Not SASC_AddValue("HOUR_15", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_15) = 0 Then
         If Not SASC_AddValue("HOUR_15", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_15", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_16) = 1 Then
         If Not SASC_AddValue("HOUR_16", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_16) = 0 Then
         If Not SASC_AddValue("HOUR_16", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_16", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_17) = 1 Then
         If Not SASC_AddValue("HOUR_17", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_17) = 0 Then
         If Not SASC_AddValue("HOUR_17", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_17", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_18) = 1 Then
         If Not SASC_AddValue("HOUR_18", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_18) = 0 Then
         If Not SASC_AddValue("HOUR_18", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_18", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_19) = 1 Then
         If Not SASC_AddValue("HOUR_19", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_19) = 0 Then
         If Not SASC_AddValue("HOUR_19", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_19", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_20) = 1 Then
         If Not SASC_AddValue("HOUR_20", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_20) = 0 Then
         If Not SASC_AddValue("HOUR_20", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_20", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_21) = 1 Then
         If Not SASC_AddValue("HOUR_21", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_21) = 0 Then
         If Not SASC_AddValue("HOUR_21", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_21", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_22) = 1 Then
         If Not SASC_AddValue("HOUR_22", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_22) = 0 Then
         If Not SASC_AddValue("HOUR_22", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_22", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
      If mCArray(i + 1, COL_GRID.HOUR_23) = 1 Then
         If Not SASC_AddValue("HOUR_23", CONST_Y, ErrMsg, i) Then GoTo DISPLAY_ERR
      ElseIf mCArray(i + 1, COL_GRID.HOUR_23) = 0 Then
         If Not SASC_AddValue("HOUR_23", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      Else
        ' Another Case
         If Not SASC_AddValue("HOUR_23", CONST_N, ErrMsg, i) Then GoTo DISPLAY_ERR
      End If
      
   Next i
   
   If Not SASC_CallService("DEP_UpdSchedule", ErrMsg, g_lTOTrans) Then GoTo DISPLAY_ERR
   If Not SASC_RetOK(ErrMsg) Then GoTo DISPLAY_ERR
   
   If Not DEP_LstSchedule(ErrMsg) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If
   Call FillData
   ShowMsg MSG_ORG_ERR_0060, vbInformation, g_SASC.fmtDBErrMsg
BEFORE_EXIT:
   Exit Sub
   
DISPLAY_ERR:
   ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DEP_LstSchedule")
   Err.Raise gErrhandler.LastErrNo, "ORG_UpdCommonProp", gErrhandler.LastErrMsg
End Sub

Private Sub DataFileExport()
On Error GoTo ErrHandle
   Dim i As Long, row As Long
   Dim arr() As String, ErrMsg As String
   
   row = GridEX1.RowCount
   If row = 0 Then
      ShowMsg MSG_ORG_ERR_0052, vbInformation, g_SASC.fmtDBErrMsg
      Exit Sub
   End If
   
   For i = 0 To row - 1
       'Validate Data
      ReDim arr(0 To 6 - 1) As String
      
   '''''''' FOR EXPORT
      arr(0) = ""
      arr(1) = ""
      arr(2) = ""
      arr(3) = mCArray(i + 1, COL_GRID.Short)
      arr(4) = ""
      arr(5) = ""
 ''00:00
      If mCArray(i + 1, COL_GRID.HOUR_00) = 1 Then
         arr(5) = "00:00"
         FLAG_HOUR_00 = True
      Else
         FLAG_HOUR_00 = False
      End If
      
 ''01:00
      If mCArray(i + 1, COL_GRID.HOUR_01) = 1 Then
         If FLAG_HOUR_00 Then
            FLAG_HOUR_01 = True
         Else
            arr(5) = "01:00"
            FLAG_HOUR_01 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_01) = 0 Then
         If FLAG_HOUR_00 Then
            arr(5) = arr(5) & "-00:59"
            mCArrayExport.Add arr
            FLAG_HOUR_01 = False
         Else
            FLAG_HOUR_01 = False
         End If
      End If

 ''02:00
      If mCArray(i + 1, COL_GRID.HOUR_02) = 1 Then
         If FLAG_HOUR_01 Then
            FLAG_HOUR_02 = True
         Else
            arr(5) = "02:00"
            FLAG_HOUR_02 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_02) = 0 Then
         If FLAG_HOUR_01 Then
            arr(5) = arr(5) & "-01:59"
            mCArrayExport.Add arr
            FLAG_HOUR_02 = False
         Else
            FLAG_HOUR_02 = False
         End If
      End If
      
 ''03:00
      If mCArray(i + 1, COL_GRID.HOUR_03) = 1 Then
         If FLAG_HOUR_02 Then
            FLAG_HOUR_03 = True
         Else
            arr(5) = "03:00"
            FLAG_HOUR_03 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_03) = 0 Then
         If FLAG_HOUR_02 Then
            arr(5) = arr(5) & "-02:59"
            mCArrayExport.Add arr
            FLAG_HOUR_03 = False
         Else
            FLAG_HOUR_03 = False
         End If
      End If
      
 ''04:00
      If mCArray(i + 1, COL_GRID.HOUR_04) = 1 Then
         If FLAG_HOUR_03 Then
            FLAG_HOUR_04 = True
         Else
            arr(5) = "04:00"
            FLAG_HOUR_04 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_04) = 0 Then
         If FLAG_HOUR_03 Then
            arr(5) = arr(5) & "-03:59"
            mCArrayExport.Add arr
            FLAG_HOUR_04 = False
         Else
            FLAG_HOUR_04 = False
         End If
      End If
      
''05:00
      If mCArray(i + 1, COL_GRID.HOUR_05) = 1 Then
         If FLAG_HOUR_04 Then
            FLAG_HOUR_05 = True
         Else
            arr(5) = "05:00"
            FLAG_HOUR_05 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_05) = 0 Then
         If FLAG_HOUR_04 Then
            arr(5) = arr(5) & "-04:59"
            mCArrayExport.Add arr
            FLAG_HOUR_05 = False
         Else
            FLAG_HOUR_05 = False
         End If
      End If
      
''06:00
      If mCArray(i + 1, COL_GRID.HOUR_06) = 1 Then
         If FLAG_HOUR_05 Then
            FLAG_HOUR_06 = True
         Else
            arr(5) = "06:00"
            FLAG_HOUR_06 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_06) = 0 Then
         If FLAG_HOUR_05 Then
            arr(5) = arr(5) & "-05:59"
            mCArrayExport.Add arr
            FLAG_HOUR_06 = False
         Else
            FLAG_HOUR_06 = False
         End If
      End If

''07:00
      If mCArray(i + 1, COL_GRID.HOUR_07) = 1 Then
         If FLAG_HOUR_06 Then
            FLAG_HOUR_07 = True
         Else
            arr(5) = "07:00"
            FLAG_HOUR_07 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_07) = 0 Then
         If FLAG_HOUR_06 Then
            arr(5) = arr(5) & "-06:59"
            mCArrayExport.Add arr
            FLAG_HOUR_07 = False
         Else
            FLAG_HOUR_07 = False
         End If
      End If
      
''08:00
      If mCArray(i + 1, COL_GRID.HOUR_08) = 1 Then
         If FLAG_HOUR_07 Then
            FLAG_HOUR_08 = True
         Else
            arr(5) = "08:00"
            FLAG_HOUR_08 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_08) = 0 Then
         If FLAG_HOUR_07 Then
            arr(5) = arr(5) & "-07:59"
            mCArrayExport.Add arr
            FLAG_HOUR_08 = False
         Else
            FLAG_HOUR_08 = False
         End If
      End If
''09:00
      If mCArray(i + 1, COL_GRID.HOUR_09) = 1 Then
         If FLAG_HOUR_08 Then
            FLAG_HOUR_09 = True
         Else
            arr(5) = "09:00"
            FLAG_HOUR_09 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_09) = 0 Then
         If FLAG_HOUR_08 Then
            arr(5) = arr(5) & "-08:59"
            mCArrayExport.Add arr
            FLAG_HOUR_09 = False
         Else
            FLAG_HOUR_09 = False
         End If
      End If
''10:00
      If mCArray(i + 1, COL_GRID.HOUR_10) = 1 Then
         If FLAG_HOUR_09 Then
            FLAG_HOUR_10 = True
         Else
            arr(5) = "10:00"
            FLAG_HOUR_10 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_10) = 0 Then
         If FLAG_HOUR_09 Then
            arr(5) = arr(5) & "-09:59"
            mCArrayExport.Add arr
            FLAG_HOUR_10 = False
         Else
            FLAG_HOUR_10 = False
         End If
      End If
''11:00
      If mCArray(i + 1, COL_GRID.HOUR_11) = 1 Then
         If FLAG_HOUR_10 Then
            FLAG_HOUR_11 = True
         Else
            arr(5) = "11:00"
            FLAG_HOUR_11 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_11) = 0 Then
         If FLAG_HOUR_10 Then
            arr(5) = arr(5) & "-10:59"
            mCArrayExport.Add arr
            FLAG_HOUR_11 = False
         Else
            FLAG_HOUR_11 = False
         End If
      End If
''12:00
      If mCArray(i + 1, COL_GRID.HOUR_12) = 1 Then
         If FLAG_HOUR_11 Then
            FLAG_HOUR_12 = True
         Else
            arr(5) = "12:00"
            FLAG_HOUR_12 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_12) = 0 Then
         If FLAG_HOUR_11 Then
            arr(5) = arr(5) & "-11:59"
            mCArrayExport.Add arr
            FLAG_HOUR_12 = False
         Else
            FLAG_HOUR_12 = False
         End If
      End If
''13:00
      If mCArray(i + 1, COL_GRID.HOUR_13) = 1 Then
         If FLAG_HOUR_12 Then
            FLAG_HOUR_13 = True
         Else
            arr(5) = "13:00"
            FLAG_HOUR_13 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_13) = 0 Then
         If FLAG_HOUR_12 Then
            arr(5) = arr(5) & "-12:59"
            mCArrayExport.Add arr
            FLAG_HOUR_13 = False
         Else
            FLAG_HOUR_13 = False
         End If
      End If
''14:00
      If mCArray(i + 1, COL_GRID.HOUR_14) = 1 Then
         If FLAG_HOUR_13 Then
            FLAG_HOUR_14 = True
         Else
            arr(5) = "14:00"
            FLAG_HOUR_14 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_14) = 0 Then
         If FLAG_HOUR_13 Then
            arr(5) = arr(5) & "-13:59"
            mCArrayExport.Add arr
            FLAG_HOUR_14 = False
         Else
            FLAG_HOUR_14 = False
         End If
      End If
      
''15:00
      If mCArray(i + 1, COL_GRID.HOUR_15) = 1 Then
         If FLAG_HOUR_14 Then
            FLAG_HOUR_15 = True
         Else
            arr(5) = "15:00"
            FLAG_HOUR_15 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_15) = 0 Then
         If FLAG_HOUR_14 Then
            arr(5) = arr(5) & "-14:59"
            mCArrayExport.Add arr
            FLAG_HOUR_15 = False
         Else
            FLAG_HOUR_15 = False
         End If
      End If
''16:00
      If mCArray(i + 1, COL_GRID.HOUR_16) = 1 Then
         If FLAG_HOUR_15 Then
            FLAG_HOUR_16 = True
         Else
            arr(5) = "16:00"
            FLAG_HOUR_16 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_16) = 0 Then
         If FLAG_HOUR_15 Then
            arr(5) = arr(5) & "-15:59"
            mCArrayExport.Add arr
            FLAG_HOUR_16 = False
         Else
            FLAG_HOUR_16 = False
         End If
      End If
''17:00
      If mCArray(i + 1, COL_GRID.HOUR_17) = 1 Then
         If FLAG_HOUR_16 Then
            FLAG_HOUR_17 = True
         Else
            arr(5) = "17:00"
            FLAG_HOUR_17 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_17) = 0 Then
         If FLAG_HOUR_16 Then
            arr(5) = arr(5) & "-16:59"
            mCArrayExport.Add arr
            FLAG_HOUR_17 = False
         Else
            FLAG_HOUR_17 = False
         End If
      End If
''18:00
      If mCArray(i + 1, COL_GRID.HOUR_18) = 1 Then
         If FLAG_HOUR_17 Then
            FLAG_HOUR_18 = True
         Else
            arr(5) = "18:00"
            FLAG_HOUR_18 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_18) = 0 Then
         If FLAG_HOUR_17 Then
            arr(5) = arr(5) & "-17:59"
            mCArrayExport.Add arr
            FLAG_HOUR_18 = False
         Else
            FLAG_HOUR_18 = False
         End If
      End If
''19:00
      If mCArray(i + 1, COL_GRID.HOUR_19) = 1 Then
         If FLAG_HOUR_18 Then
            FLAG_HOUR_19 = True
         Else
            arr(5) = "19:00"
            FLAG_HOUR_19 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_19) = 0 Then
         If FLAG_HOUR_18 Then
            arr(5) = arr(5) & "-18:59"
            mCArrayExport.Add arr
            FLAG_HOUR_19 = False
         Else
            FLAG_HOUR_19 = False
         End If
      End If
''20:00
      If mCArray(i + 1, COL_GRID.HOUR_20) = 1 Then
         If FLAG_HOUR_19 Then
            FLAG_HOUR_20 = True
         Else
            arr(5) = "20:00"
            FLAG_HOUR_20 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_20) = 0 Then
         If FLAG_HOUR_19 Then
            arr(5) = arr(5) & "-19:59"
            mCArrayExport.Add arr
            FLAG_HOUR_20 = False
         Else
            FLAG_HOUR_20 = False
         End If
      End If
''21:00
      If mCArray(i + 1, COL_GRID.HOUR_21) = 1 Then
         If FLAG_HOUR_20 Then
            FLAG_HOUR_21 = True
         Else
            arr(5) = "21:00"
            FLAG_HOUR_21 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_21) = 0 Then
         If FLAG_HOUR_20 Then
            arr(5) = arr(5) & "-20:59"
            mCArrayExport.Add arr
            FLAG_HOUR_21 = False
         Else
            FLAG_HOUR_21 = False
         End If
      End If
''22:00
      If mCArray(i + 1, COL_GRID.HOUR_22) = 1 Then
         If FLAG_HOUR_21 Then
            FLAG_HOUR_22 = True
         Else
            arr(5) = "22:00"
            FLAG_HOUR_22 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_22) = 0 Then
         If FLAG_HOUR_21 Then
            arr(5) = arr(5) & "-21:59"
            mCArrayExport.Add arr
            FLAG_HOUR_22 = False
         Else
            FLAG_HOUR_22 = False
         End If
      End If
''23:00
      If mCArray(i + 1, COL_GRID.HOUR_23) = 1 Then
         If FLAG_HOUR_22 Then
            arr(5) = arr(5) & "-23:59"
            mCArrayExport.Add arr
            FLAG_HOUR_23 = True
         Else
            arr(5) = "23:00-23:59"
            mCArrayExport.Add arr
            FLAG_HOUR_23 = True
         End If
      ElseIf mCArray(i + 1, COL_GRID.HOUR_23) = 0 Then
         If FLAG_HOUR_22 Then
            arr(5) = arr(5) & "-23:59"
            mCArrayExport.Add arr
            FLAG_HOUR_23 = False
         Else
            FLAG_HOUR_23 = False
         End If
      End If
      
'      mCArrayExport.Add arr
   Next i
   
BEFORE_EXIT:
   Exit Sub
   
DISPLAY_ERR:
   ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DataFileExport")
   Err.Raise gErrhandler.LastErrNo, "ORG_UpdCommonProp", gErrhandler.LastErrMsg
End Sub


Private Function DEP_LstSchedule(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim n As Long, i As Long, row As Long
   Dim arr(0 To COL_GRID.COL_COUNT - 1)
   
   DEP_LstSchedule = False
   
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("DEP_LstSchedule", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   mCArray.Clear
   For i = 0 To n - 1
      arr(COL_GRID.PK) = g_SASC.GetValue("WEEKDAY", i)
      
      Select Case val(arr(COL_GRID.PK))
         Case CONST_MEM_MONDAY
            arr(COL_GRID.Weekday) = CONST_DIS_MONDAY
            arr(COL_GRID.Short) = CONST_SH_DIS_MONDAY
         Case CONST_MEM_TUESDAY
            arr(COL_GRID.Weekday) = CONST_DIS_TUESDAY
            arr(COL_GRID.Short) = CONST_SH_DIS_TUESDAY
         Case CONST_MEM_WEDNESDAY
            arr(COL_GRID.Weekday) = CONST_DIS_WEDNESDAY
            arr(COL_GRID.Short) = CONST_SH_DIS_WEDNESDAY
         Case CONST_MEM_THUESDAY
            arr(COL_GRID.Weekday) = CONST_DIS_THUESDAY
            arr(COL_GRID.Short) = CONST_SH_DIS_THUESDAY
         Case CONST_MEM_FRIDAY
            arr(COL_GRID.Weekday) = CONST_DIS_FRIDAY
            arr(COL_GRID.Short) = CONST_SH_DIS_FRIDAY
         Case CONST_MEM_SATURDAY
            arr(COL_GRID.Weekday) = CONST_DIS_SATURDAY
            arr(COL_GRID.Short) = CONST_SH_DIS_SATURDAY
         Case CONST_MEM_SUNDAY
            arr(COL_GRID.Weekday) = CONST_DIS_SUNDAY
            arr(COL_GRID.Short) = CONST_SH_DIS_SUNDAY
         Case val(arr(COL_GRID.PK))
            arr(COL_GRID.Weekday) = arr(COL_GRID.PK)
            arr(COL_GRID.Short) = arr(COL_GRID.PK)
            'Another Case
            
      End Select
      
      
      arr(COL_GRID.HOUR_00) = g_SASC.GetValue("HOUR_00", i)
      If arr(COL_GRID.HOUR_00) = CONST_Y Then
         arr(COL_GRID.HOUR_00) = 1
      ElseIf arr(COL_GRID.HOUR_00) = CONST_N Then
         arr(COL_GRID.HOUR_00) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_01) = g_SASC.GetValue("HOUR_01", i)
      If arr(COL_GRID.HOUR_01) = CONST_Y Then
         arr(COL_GRID.HOUR_01) = 1
      ElseIf arr(COL_GRID.HOUR_01) = CONST_N Then
         arr(COL_GRID.HOUR_01) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_02) = g_SASC.GetValue("HOUR_02", i)
      If arr(COL_GRID.HOUR_02) = CONST_Y Then
         arr(COL_GRID.HOUR_02) = 1
      ElseIf arr(COL_GRID.HOUR_02) = CONST_N Then
         arr(COL_GRID.HOUR_02) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_03) = g_SASC.GetValue("HOUR_03", i)
      If arr(COL_GRID.HOUR_03) = CONST_Y Then
         arr(COL_GRID.HOUR_03) = 1
      ElseIf arr(COL_GRID.HOUR_03) = CONST_N Then
         arr(COL_GRID.HOUR_03) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_04) = g_SASC.GetValue("HOUR_04", i)
      If arr(COL_GRID.HOUR_04) = CONST_Y Then
         arr(COL_GRID.HOUR_04) = 1
      ElseIf arr(COL_GRID.HOUR_04) = CONST_N Then
         arr(COL_GRID.HOUR_04) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_05) = g_SASC.GetValue("HOUR_05", i)
      If arr(COL_GRID.HOUR_05) = CONST_Y Then
         arr(COL_GRID.HOUR_05) = 1
      ElseIf arr(COL_GRID.HOUR_05) = CONST_N Then
         arr(COL_GRID.HOUR_05) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_06) = g_SASC.GetValue("HOUR_06", i)
      If arr(COL_GRID.HOUR_06) = CONST_Y Then
         arr(COL_GRID.HOUR_06) = 1
      ElseIf arr(COL_GRID.HOUR_06) = CONST_N Then
         arr(COL_GRID.HOUR_06) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_07) = g_SASC.GetValue("HOUR_07", i)
      If arr(COL_GRID.HOUR_07) = CONST_Y Then
         arr(COL_GRID.HOUR_07) = 1
      ElseIf arr(COL_GRID.HOUR_07) = CONST_N Then
         arr(COL_GRID.HOUR_07) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_08) = g_SASC.GetValue("HOUR_08", i)
      If arr(COL_GRID.HOUR_08) = CONST_Y Then
         arr(COL_GRID.HOUR_08) = 1
      ElseIf arr(COL_GRID.HOUR_08) = CONST_N Then
         arr(COL_GRID.HOUR_08) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_09) = g_SASC.GetValue("HOUR_09", i)
      If arr(COL_GRID.HOUR_09) = CONST_Y Then
         arr(COL_GRID.HOUR_09) = 1
      ElseIf arr(COL_GRID.HOUR_09) = CONST_N Then
         arr(COL_GRID.HOUR_09) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_10) = g_SASC.GetValue("HOUR_10", i)
      If arr(COL_GRID.HOUR_10) = CONST_Y Then
         arr(COL_GRID.HOUR_10) = 1
      ElseIf arr(COL_GRID.HOUR_10) = CONST_N Then
         arr(COL_GRID.HOUR_10) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_11) = g_SASC.GetValue("HOUR_11", i)
      If arr(COL_GRID.HOUR_11) = CONST_Y Then
         arr(COL_GRID.HOUR_11) = 1
      ElseIf arr(COL_GRID.HOUR_11) = CONST_N Then
         arr(COL_GRID.HOUR_11) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_12) = g_SASC.GetValue("HOUR_12", i)
      If arr(COL_GRID.HOUR_12) = CONST_Y Then
         arr(COL_GRID.HOUR_12) = 1
      ElseIf arr(COL_GRID.HOUR_12) = CONST_N Then
         arr(COL_GRID.HOUR_12) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_13) = g_SASC.GetValue("HOUR_13", i)
      If arr(COL_GRID.HOUR_13) = CONST_Y Then
         arr(COL_GRID.HOUR_13) = 1
      ElseIf arr(COL_GRID.HOUR_13) = CONST_N Then
         arr(COL_GRID.HOUR_13) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_14) = g_SASC.GetValue("HOUR_14", i)
      If arr(COL_GRID.HOUR_14) = CONST_Y Then
         arr(COL_GRID.HOUR_14) = 1
      ElseIf arr(COL_GRID.HOUR_14) = CONST_N Then
         arr(COL_GRID.HOUR_14) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_15) = g_SASC.GetValue("HOUR_15", i)
      If arr(COL_GRID.HOUR_15) = CONST_Y Then
         arr(COL_GRID.HOUR_15) = 1
      ElseIf arr(COL_GRID.HOUR_15) = CONST_N Then
         arr(COL_GRID.HOUR_15) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_16) = g_SASC.GetValue("HOUR_16", i)
      If arr(COL_GRID.HOUR_16) = CONST_Y Then
         arr(COL_GRID.HOUR_16) = 1
      ElseIf arr(COL_GRID.HOUR_16) = CONST_N Then
         arr(COL_GRID.HOUR_16) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_17) = g_SASC.GetValue("HOUR_17", i)
      If arr(COL_GRID.HOUR_17) = CONST_Y Then
         arr(COL_GRID.HOUR_17) = 1
      ElseIf arr(COL_GRID.HOUR_17) = CONST_N Then
         arr(COL_GRID.HOUR_17) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_18) = g_SASC.GetValue("HOUR_18", i)
      If arr(COL_GRID.HOUR_18) = CONST_Y Then
         arr(COL_GRID.HOUR_18) = 1
      ElseIf arr(COL_GRID.HOUR_18) = CONST_N Then
         arr(COL_GRID.HOUR_18) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_19) = g_SASC.GetValue("HOUR_19", i)
      If arr(COL_GRID.HOUR_19) = CONST_Y Then
         arr(COL_GRID.HOUR_19) = 1
      ElseIf arr(COL_GRID.HOUR_19) = CONST_N Then
         arr(COL_GRID.HOUR_19) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_20) = g_SASC.GetValue("HOUR_20", i)
      If arr(COL_GRID.HOUR_20) = CONST_Y Then
         arr(COL_GRID.HOUR_20) = 1
      ElseIf arr(COL_GRID.HOUR_20) = CONST_N Then
         arr(COL_GRID.HOUR_20) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_21) = g_SASC.GetValue("HOUR_21", i)
      If arr(COL_GRID.HOUR_21) = CONST_Y Then
         arr(COL_GRID.HOUR_21) = 1
      ElseIf arr(COL_GRID.HOUR_21) = CONST_N Then
         arr(COL_GRID.HOUR_21) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_22) = g_SASC.GetValue("HOUR_22", i)
      If arr(COL_GRID.HOUR_22) = CONST_Y Then
         arr(COL_GRID.HOUR_22) = 1
      ElseIf arr(COL_GRID.HOUR_22) = CONST_N Then
         arr(COL_GRID.HOUR_22) = 0
      Else
         'Another Case
      End If
      
      arr(COL_GRID.HOUR_23) = g_SASC.GetValue("HOUR_23", i)
      If arr(COL_GRID.HOUR_23) = CONST_Y Then
         arr(COL_GRID.HOUR_23) = 1
      ElseIf arr(COL_GRID.HOUR_23) = CONST_N Then
         arr(COL_GRID.HOUR_23) = 0
      Else
         'Another Case
      End If
      mCArray.Add arr
   Next i
   mCGridEx.Rebind
   DEP_LstSchedule = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DEP_LstSchedule")
   Err.Raise gErrhandler.LastErrNo, "DEP_LstSchedule", gErrhandler.LastErrMsg
End Function

Private Sub cmdMain_Click(Index As Integer)
On Error GoTo ErrHandle
Dim ser As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Select Case Index
      Case 0
         Set mCArrayExport = New CgrdArray
         mCArrayExport.Init 6
         mCArrayExport.Clear
         Call DataFileExport
         Call ExportFile
         FileOk = False
         Call ConnectDTMW
      Case 1 'Exit
         If Not mLock Is Nothing Then mLock.UnlockUI
         Unload Me
         FileOk = True
         Exit Sub
      Case 2
         Call UpdScheduleGRID
         FileOk = True
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If FileOk Then
      mLock.UnlockUI
   Else
      mLock.LockUI
   End If
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMain_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GenSerial() As String
   Dim lenStr As Integer
   Dim theSerial As String
   Dim secretWord As String
   theSerial = ""
   secretWord = ""
   For lenStr = 0 To 128
      secretWord = Trim(Str(17 * (lenStr + 3)))
      theSerial = theSerial & secretWord
      lenStr = lenStr + Len(secretWord)
      lenStr = lenStr - 1
   Next lenStr
   theSerial = "Z" & Right(theSerial, Len(theSerial) - 1)
   GenSerial = theSerial
End Function



Private Sub ConnectDTMW()
   On Error GoTo ErrHandle
   Dim state As String
   
   SNC3_51.DisConnect
'   SNC3_51.Host = "192.2.200.148"
SNC3_51.Host = g_UserInfo.Host
'   SNC3_51.Port = 30016
SNC3_51.Port = g_UserInfo.Port
   SNC3_51.Serial = GenSerial
   SNC3_51.MinorTimeout = 1
   SNC3_51.Connect
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "ConnectDTMW")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetSerial() As String
Dim i As Integer
Dim j As Integer
Dim sTemp As String
Dim ser As String

   For i = 0 To 128 - 1
      j = 17 * (i + 3)
      
      ser = ser & Left(CStr(j), 1)
      sTemp = ser
      ser = "Z"
      ser = ser & Mid(sTemp, 2)
   Next i
GetSerial = ser
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim s As String
   Dim sErrMsg As String
   Set mLock = New clsLockUI
   mLock.Init Me
   Theme_SetForm Me
   Call Init_Control
   
   If Not EMS_GetDTMWCommonProperty(sErrMsg, g_UserInfo.Host, g_UserInfo.Port) Then
      Call ShowMsg(sErrMsg, vbInformation, g_SASC.fmtDBErrMsg)
      GoTo BEFORE_EXIT
   End If
   If Not DEP_LstSchedule(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   Picture1.BackColor = frmDOHDEP001.BackColor
   
   DoEvents
   mCGridEx.Refresh
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
   On Error GoTo ErrHandle
   If Not mCArray Is Nothing Then Set mCArray = Nothing
   If Not mCGridEx Is Nothing Then Set mCGridEx = Nothing
   If Not mLock Is Nothing Then Set mLock = Nothing
   RestoreStatus
   Set frmDOHDEP001 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Validate_Data(ByVal row As Long, ByRef ErrMsg As String, ByRef ErrCol As Long) As Boolean
On Error GoTo ErrHandle
   Validate_Data = False
   If Not Validate_Range(mCArray(row, COL_GRID.PK), 1, 1, "วันที่", ErrMsg) Then
      ErrCol = 1
      Exit Function
   End If
   
   Validate_Data = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
Call FillData
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GrdEx_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub FillData()
On Error GoTo ErrHandle
If mCArray.ItemCount > 0 Then
     txtDay.Text = mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.Weekday)
     txtRow.Text = GridEX1.row
     chk00.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_00))
     chk01.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_01))
     chk02.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_02))
     chk03.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_03))
     chk04.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_04))
     chk05.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_05))
     chk06.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_06))
     chk07.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_07))
     chk08.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_08))
     chk09.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_09))
     chk10.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_10))
     chk11.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_11))
     chk12.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_12))
     chk13.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_13))
     chk14.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_14))
     chk15.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_15))
     chk16.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_16))
     chk17.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_17))
     chk18.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_18))
     chk19.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_19))
     chk20.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_20))
     chk21.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_21))
     chk22.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_22))
     chk23.Value = val(mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_23))
End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub UpdScheduleGRID()
On Error GoTo ErrHandle
Dim row As Long
row = val(txtRow.Text)
If row > 0 Then
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_00) = chk00.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_01) = chk01.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_02) = chk02.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_03) = chk03.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_04) = chk04.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_05) = chk05.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_06) = chk06.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_07) = chk07.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_08) = chk08.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_09) = chk09.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_10) = chk10.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_11) = chk11.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_12) = chk12.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_13) = chk13.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_14) = chk14.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_15) = chk15.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_16) = chk16.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_17) = chk17.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_18) = chk18.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_19) = chk19.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_20) = chk20.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_21) = chk21.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_22) = chk22.Value
   mCArray.data(GridEX1.RowIndex(GridEX1.row), COL_GRID.HOUR_23) = chk23.Value
   mCGridEx.Rebind
   GridEX1.MoveToRowIndex row
   Call FillData
End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData")
   Err.Raise gErrhandler.LastErrNo, "FillData", gErrhandler.LastErrMsg
End Sub

Private Sub SNC3_51_CError(ByVal ErrorType As Long, ByVal ErrorNo As Long, ByVal ErrorString As String)
   MsgBox ErrorString
   FileOk = True
End Sub

Private Sub SNC3_51_Disconnected()
   If FileOk Then
      mLock.UnlockUI
   Else
      mLock.LockUI
   End If
End Sub

Private Sub SNC3_51_MsgReply(ByVal ret As Long, ByVal Message As String)
      'ใช้งาน
   Dim msgReply As String
   msgReply = Left(Message, 9)
         
   Select Case msgReply
      Case "UPDATE|OK"
         SNC3_51.SendFile App.path & "\deploywindow.txt"
      Case "RESTART|O"
         If FileOk Then
            Call DEP_UpdSchedule
         Else
            ShowMsg "ไม่สามารถส่งไฟล์(DTMW)ได้", vbExclamation, ""
            FileOk = True
         End If
         SNC3_51.DisConnect
   End Select
End Sub

Private Sub SNC3_51_Ready()
   SNC3_51.SendMsg ("UPDATE|deploywindow.txt|")
   'ใช้งาน
End Sub

Private Sub SNC3_51_RecvFileError(ByVal ErrorString As String)
   MsgBox ErrorString
   FileOk = True
End Sub

Private Sub SNC3_51_SendFileError(ByVal ErrorString As String)
   MsgBox ErrorString
   FileOk = True
End Sub

Private Sub SNC3_51_SendFileOK()
      'ใช้งาน
   FileOk = True
   SNC3_51.SendMsg ("RESTART|5|")
End Sub
