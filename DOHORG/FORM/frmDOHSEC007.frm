VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmDOHSEC007 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ข้อมูลจังหวัด"
   ClientHeight    =   8175
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11865
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8175
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin SmartUI.SUIFrame SUIFrame2 
      Height          =   2610
      Left            =   930
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   4995
      Width           =   10005
      _ExtentX        =   17648
      _ExtentY        =   4604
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
      bordercolor1    =   8421504
      bordercolor2    =   14737632
      bordercolor3    =   8421504
      backcolor       =   -2147483633
      backstyle       =   1
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   0
         Left            =   360
         TabIndex        =   1
         Top             =   300
         Width           =   1950
         _ExtentX        =   3440
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "5"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1200"
         caption         =   "รหัส :"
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
         textdisablebkcolor=   12648447
         textlockedcolor =   -2147483643
         textalignment   =   2
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   2
         Left            =   6810
         TabIndex        =   3
         Top             =   300
         Width           =   1395
         _ExtentX        =   2461
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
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
         captionwidth    =   "600"
         caption         =   "สถานะ :"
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
         textalignment   =   2
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   3
         Left            =   360
         TabIndex        =   5
         Top             =   990
         Width           =   6120
         _ExtentX        =   10795
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "250"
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
         captionwidth    =   "1200"
         caption         =   "ภาค :"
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
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   4
         Left            =   360
         TabIndex        =   6
         Top             =   1335
         Width           =   7845
         _ExtentX        =   13838
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "250"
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
         captionwidth    =   "1200"
         caption         =   "หมายเหตุ :"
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
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   5
         Left            =   360
         TabIndex        =   7
         Top             =   1680
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "32"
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
         captionwidth    =   "1200"
         caption         =   "ผู้สร้าง :"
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
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   6
         Left            =   3585
         TabIndex        =   8
         Top             =   1680
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "32"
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
         captionwidth    =   "1200"
         caption         =   "วันที่สร้าง :"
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
         textalignment   =   2
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   7
         Left            =   360
         TabIndex        =   9
         Top             =   2025
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "32"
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
         captionwidth    =   "1200"
         caption         =   "ผู้แก้ไข :"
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
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   8
         Left            =   3585
         TabIndex        =   10
         Top             =   2025
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "32"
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
         captionwidth    =   "1200"
         caption         =   "วันที่แก้ไข :"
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
         textalignment   =   2
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   1
         Left            =   2280
         TabIndex        =   2
         Top             =   300
         Width           =   4200
         _ExtentX        =   7408
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "250"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1000"
         caption         =   "ชื่อ   ไทย :"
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
         textdisablebkcolor=   12648447
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtPrv 
         Height          =   345
         Index           =   9
         Left            =   2280
         TabIndex        =   4
         Top             =   645
         Width           =   4200
         _ExtentX        =   7408
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "250"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1000"
         caption         =   "อังกฤษ :"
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
         textdisablebkcolor=   12648447
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "หน้าหลัก"
      Height          =   360
      Index           =   3
      Left            =   9765
      MaskColor       =   &H80000012&
      TabIndex        =   14
      Top             =   7700
      WhatsThisHelpID =   1
      Width           =   1170
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "ลบ"
      Enabled         =   0   'False
      Height          =   360
      Index           =   2
      Left            =   3405
      MaskColor       =   &H80000012&
      TabIndex        =   13
      Tag             =   "0"
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "แก้ไข"
      Enabled         =   0   'False
      Height          =   360
      Index           =   1
      Left            =   2145
      MaskColor       =   &H80000012&
      TabIndex        =   12
      Tag             =   "0"
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "เพิ่ม"
      Enabled         =   0   'False
      Height          =   360
      Index           =   0
      Left            =   885
      MaskColor       =   &H80000012&
      TabIndex        =   11
      Tag             =   "0"
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4575
      Left            =   930
      TabIndex        =   0
      Top             =   375
      Width           =   10005
      _ExtentX        =   17648
      _ExtentY        =   8070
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
      Column(1)       =   "frmDOHSEC007.frx":0000
      Column(2)       =   "frmDOHSEC007.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmDOHSEC007.frx":016C
      FormatStyle(2)  =   "frmDOHSEC007.frx":0228
      FormatStyle(3)  =   "frmDOHSEC007.frx":0384
      FormatStyle(4)  =   "frmDOHSEC007.frx":0434
      FormatStyle(5)  =   "frmDOHSEC007.frx":04E8
      FormatStyle(6)  =   "frmDOHSEC007.frx":05C0
      ImageCount      =   0
      PrinterProperties=   "frmDOHSEC007.frx":0678
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "รายชื่อจังหวัด"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   0
      Left            =   930
      TabIndex        =   15
      Top             =   180
      Width           =   1410
   End
End
Attribute VB_Name = "frmDOHSEC007"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmDOHSEC007"
Private Const OBJECT_CODE = "ORGS004"

Private mLock As clsLockUI
Private m_arr As CgrdArray
Private WithEvents m_grd As CGridEX
Attribute m_grd.VB_VarHelpID = -1
Private m_lCurRow As Long
Private m_PRV_ID As String

Private Const CN_PRV_CODE = 0
Private Const CN_PRV_NAME = 1
Private Const CN_PRV_NAME_EN = 2
Private Const CN_REGION_CODE = 3
Private Const CN_STATUS = 4
Private Const CN_REMARK = 5
Private Const CN_PRV_ID = 6
Private Const CN_CREATE_USER = 7
Private Const CN_CREATE_DATETIME = 8
Private Const CN_UPDATE_USER = 9
Private Const CN_UPDATE_DATETIME = 10
Private Const CN_COL_COUNT = 11


Public Property Get ObjCode()
On Error GoTo ErrHandle
   ObjCode = OBJECT_CODE
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ObjCode")
   Err.Raise gErrhandler.LastErrNo, "PropGet_ObjCode", gErrhandler.LastErrMsg
End Property

Private Sub init_grid()
On Error GoTo ErrHandle
   Dim col As JSColumn
   Dim i As Long
   
   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = False
   
   GridEX1.Columns.Clear
   Set col = GridEX1.Columns.Add("รหัสจังหวัด", jgexText, jgexEditTextBox)
   col.Width = 500
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   
   Set col = GridEX1.Columns.Add("ชื่อจังหวัด(ไทย)", jgexText, jgexEditTextBox)
   col.Width = 2000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   
   Set col = GridEX1.Columns.Add("ชื่อจังหวัด(อังกฤษ)", jgexText, jgexEditTextBox)
   col.Width = 2000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   
   Set col = GridEX1.Columns.Add("ภาค", jgexText, jgexEditTextBox)
   col.Width = 2000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
   col.HasValueList = True
   col.ValueList.Clear
   For i = 0 To g_LkRegion.Count - 1
      col.ValueList.Add g_LkRegion.ValueEx(i, "REGION_CODE"), g_LkRegion.ValueEx(i, "REGION_NAME")
   Next i
   
   Set col = GridEX1.Columns.Add("สถานะ", jgexText, jgexEditTextBox)
   col.Width = 500
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   col.HasValueList = True
   col.ValueList.Clear
   col.ValueList.Add CODE_STATUS_E, DESC_STATUS_E
   col.ValueList.Add CODE_STATUS_D, DESC_STATUS_D
   
   Set m_arr = New CgrdArray
   m_arr.Init CN_COL_COUNT
   Set m_grd = New CGridEX
   Call m_grd.InitObject(GridEX1, m_arr, , True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "init_grid")
   Err.Raise gErrhandler.LastErrNo, "init_grid", gErrhandler.LastErrMsg
End Sub


Private Function ORG_LstPrv(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long, Row As Long
   Dim arr(0 To CN_COL_COUNT - 1)
   ORG_LstPrv = False
   If Not SASC_AddValue("USER_ID", CStr(g_UserInfo.UserID), ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("ORG_LstPrv", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   m_arr.Clear
   For i = 0 To n - 1
      arr(CN_PRV_CODE) = g_SASC.GetValue("PRV_CODE", i)
      arr(CN_PRV_NAME) = g_SASC.GetValue("PRV_NAME", i)
      arr(CN_PRV_NAME_EN) = g_SASC.GetValue("PRV_NAME_EN", i)
      arr(CN_REGION_CODE) = g_SASC.GetValue("REGION_CODE", i)
      arr(CN_STATUS) = g_SASC.GetValue("STATUS", i)
      arr(CN_REMARK) = g_SASC.GetValue("REMARK", i)
      arr(CN_PRV_ID) = g_SASC.GetValue("PRV_ID", i)
      arr(CN_CREATE_USER) = g_SASC.GetValue("CREATE_USER", i)
      arr(CN_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", i)
      arr(CN_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", i)
      arr(CN_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", i)
      m_arr.Add arr
      
      If arr(CN_PRV_ID) = m_PRV_ID Then Row = i + 1
   Next i
   If Row = 0 Then
      If m_lCurRow > m_arr.ItemCount Then
         Row = m_arr.ItemCount
      ElseIf m_lCurRow = 0 Then
         Row = 1
      End If
   End If
   m_lCurRow = Row
   
   m_grd.Rebind
   GridEX1.MoveToRowIndex Row
   ORG_LstPrv = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ORG_LstPrv")
   Err.Raise gErrhandler.LastErrNo, "ORG_LstPrv", gErrhandler.LastErrMsg
End Function

Private Sub PRV_Add()
On Error GoTo ErrHandle
   Dim ErrMsg As String
   Dim bRet As Boolean
   Dim frm As frmDOHSEC007_2
   Dim arr(0 To CN_COL_COUNT - 1) As String
   Dim s As String
   

   Set frm = New frmDOHSEC007_2
   Do
      frm.Show vbModal
      
      If frm.RetVal = ev_RET_CANCEL Then
         Unload frm
         Exit Sub
      End If
   
      arr(CN_PRV_CODE) = frm.PRV_CODE
      arr(CN_PRV_NAME) = frm.PRV_NAME
      arr(CN_PRV_NAME_EN) = frm.PRV_NAME_EN
      arr(CN_REGION_CODE) = frm.REGION_CODE
      arr(CN_STATUS) = frm.Status
      arr(CN_REMARK) = frm.Remark
      
      If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("PRV_CODE", arr(CN_PRV_CODE), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("PRV_NAME", arr(CN_PRV_NAME), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("PRV_NAME_EN", arr(CN_PRV_NAME_EN), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("REGION_CODE", arr(CN_REGION_CODE), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("STATUS", arr(CN_STATUS), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("REMARK", arr(CN_REMARK), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      
      bRet = SASC_CallService("ORG_InsPrv", ErrMsg, g_lTOTrans)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
      bRet = SASC_RetOK(ErrMsg)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
DISPLAY_LOOP_ERR:
      If Not bRet Then
         ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      End If
   Loop Until bRet
   Unload frm
   m_PRV_ID = g_SASC.GetValue("PRV_ID")
   If Not ORG_LstPrv(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   
BEFORE_EXIT:
   Exit Sub
   
DISPLAY_ERR:
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   If Not bRet Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   Exit Sub
   
ErrHandle:
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   Call gErrhandler.LogError(MODULE_NAME, "PRV_Add")
   Err.Raise gErrhandler.LastErrNo, "PRV_Add", gErrhandler.LastErrMsg
End Sub

Private Sub PRV_Upd()
On Error GoTo ErrHandle
   Dim ErrMsg As String
   Dim bRet As Boolean
   Dim frm As frmDOHSEC007_2
   Dim arr(0 To CN_COL_COUNT - 1) As String
   Dim Row As Long
   
   
   Row = GridEX1.RowIndex(GridEX1.Row)
   If Row = 0 Then
      ErrMsg = MSG_ORG_ERR_0050
      GoTo DISPLAY_ERR
   End If
   
   Set frm = New frmDOHSEC007_2
   frm.PRV_CODE = m_arr(Row, CN_PRV_CODE)
   frm.PRV_NAME = m_arr(Row, CN_PRV_NAME)
   frm.PRV_NAME_EN = m_arr(Row, CN_PRV_NAME_EN)
   frm.REGION_CODE = m_arr(Row, CN_REGION_CODE)
   frm.Status = m_arr(Row, CN_STATUS)
   frm.Remark = m_arr(Row, CN_REMARK)
   
   Do
      frm.Show vbModal
      
      If frm.RetVal = ev_RET_CANCEL Then
         Unload frm
         Exit Sub
      End If
   
      arr(CN_PRV_CODE) = frm.PRV_CODE
      arr(CN_PRV_NAME) = frm.PRV_NAME
      arr(CN_PRV_NAME_EN) = frm.PRV_NAME_EN
      arr(CN_REGION_CODE) = frm.REGION_CODE
      arr(CN_STATUS) = frm.Status
      arr(CN_REMARK) = frm.Remark
      
      If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("PRV_CODE", arr(CN_PRV_CODE), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("PRV_NAME", arr(CN_PRV_NAME), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("PRV_NAME_EN", arr(CN_PRV_NAME_EN), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("REGION_CODE", arr(CN_REGION_CODE), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("STATUS", arr(CN_STATUS), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("REMARK", arr(CN_REMARK), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("PRV_ID", m_arr(Row, CN_PRV_ID), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      
      bRet = SASC_CallService("ORG_UpdPrv", ErrMsg, g_lTOTrans)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
      bRet = SASC_RetOK(ErrMsg)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
      
DISPLAY_LOOP_ERR:
      If Not bRet Then
         ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      End If
   Loop Until bRet
   Unload frm
   
   If Not ORG_LstPrv(ErrMsg) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
BEFORE_EXIT:
   Exit Sub
   
DISPLAY_ERR:
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   Exit Sub
   
ErrHandle:
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   Call gErrhandler.LogError(MODULE_NAME, "PRV_Upd")
   Err.Raise gErrhandler.LastErrNo, "PRV_Upd", gErrhandler.LastErrMsg
End Sub


Private Sub PRV_Del()
On Error GoTo ErrHandle
   Dim ErrMsg As String
   Dim Row As Long
   
      
   Row = GridEX1.RowIndex(GridEX1.Row)
   If Row = 0 Then GoTo DISPLAY_ERR
   
   If ShowMsg(ERR_FormatMsg(MSG_ORG_ERR_0058, m_arr(Row, CN_PRV_NAME)), vbOKCancel) = vbCancel Then Exit Sub
      
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then GoTo DISPLAY_ERR
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then GoTo DISPLAY_ERR
   If Not SASC_AddValue("PRV_ID", m_arr(Row, CN_PRV_ID), ErrMsg) Then GoTo DISPLAY_ERR
      
   If Not SASC_CallService("ORG_DelPrv", ErrMsg, g_lTOTrans) Then GoTo DISPLAY_ERR
   If Not SASC_RetOK(ErrMsg) Then GoTo DISPLAY_ERR
   
   If Not ORG_LstPrv(ErrMsg) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   
BEFORE_EXIT:
   Exit Sub
   
DISPLAY_ERR:
   ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   Exit Sub
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PRV_Del")
   Err.Raise gErrhandler.LastErrNo, "PRV_Del", gErrhandler.LastErrMsg
End Sub



Private Sub Refresh_Detail()
On Error GoTo ErrHandle
   m_lCurRow = GridEX1.RowIndex(GridEX1.Row)
   If m_lCurRow <= 0 Then
      m_PRV_ID = ""
      txtPrv(0).Text = ""
      txtPrv(1).Text = ""
      txtPrv(2).Text = ""
      txtPrv(3).Text = ""
      txtPrv(4).Text = ""
      txtPrv(5).Text = ""
      txtPrv(6).Text = ""
      txtPrv(7).Text = ""
      txtPrv(8).Text = ""
      txtPrv(9).Text = ""
   Else
      m_PRV_ID = m_arr(m_lCurRow, CN_PRV_ID)
      txtPrv(0).Text = m_arr(m_lCurRow, CN_PRV_CODE)
      txtPrv(1).Text = m_arr(m_lCurRow, CN_PRV_NAME)
      txtPrv(2).Text = g_lkStatus.Value(m_arr(m_lCurRow, CN_STATUS), "DESC")
      txtPrv(3).Text = g_LkRegion.Value(m_arr(m_lCurRow, CN_REGION_CODE), "REGION_NAME")
      txtPrv(4).Text = m_arr(m_lCurRow, CN_REMARK)
      txtPrv(5).Text = m_arr(m_lCurRow, CN_CREATE_USER)
      txtPrv(6).Text = DateYMD2DMY(m_arr(m_lCurRow, CN_CREATE_DATETIME), True)
      txtPrv(7).Text = m_arr(m_lCurRow, CN_UPDATE_USER)
      txtPrv(8).Text = DateYMD2DMY(m_arr(m_lCurRow, CN_UPDATE_DATETIME), True)
      txtPrv(9).Text = m_arr(m_lCurRow, CN_PRV_NAME_EN)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Refresh_Detail")
   Err.Raise gErrhandler.LastErrNo, "Refresh_Detail", gErrhandler.LastErrMsg
End Sub

Private Sub cmdTaskbar_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim s As String
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0
         Call PRV_Add
         
      Case 1
         Call PRV_Upd
         
      Case 2
         Call PRV_Del
         
      Case 3
         Unload Me
         Exit Sub
   End Select
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTaskbar_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function Assign_Permission(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long
   
   Assign_Permission = False
         
   'Prepair service input
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", g_UserInfo.AppID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", g_UserInfo.AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_CODE", OBJECT_CODE, ErrMsg) Then Exit Function
   
   'Call service
   If Not SASC_CallService("SEC_GetPermission", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      Select Case g_SASC.GetValue("SERVICE_CODE", i)
         Case "ADD"
            cmdTaskbar(0).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdTaskbar(0).Enabled = cmdTaskbar(0).Tag
            
         Case "EDIT"
            cmdTaskbar(1).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdTaskbar(1).Enabled = cmdTaskbar(1).Tag
            
         Case "DELETE"
            cmdTaskbar(2).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdTaskbar(2).Enabled = cmdTaskbar(2).Tag
      End Select
   Next i
   
   Assign_Permission = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Assign_Permission")
   Err.Raise gErrhandler.LastErrNo, "Assign_Permission", gErrhandler.LastErrMsg
End Function





Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim s As String
   
   Set mLock = New clsLockUI
   mLock.Init Me
   
   If Not g_LkRegion.QueryData Then
      ShowMsg g_LkRegion.ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   If Not Assign_Permission(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   Call init_grid
   Call Theme_SetForm(Me)
   Call Theme_SetGrid(m_grd)
   
   If Not ORG_LstPrv(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   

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
   Set m_arr = Nothing
   Set m_grd = Nothing
   Set mLock = Nothing
   RestoreStatus
   Set frmDOHSEC007 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   
   Refresh_Detail
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

