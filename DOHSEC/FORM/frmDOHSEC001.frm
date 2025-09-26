VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmDOHSEC001 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00D5F8FB&
   BorderStyle     =   0  'None
   Caption         =   "จัดการชื่อระบบงาน"
   ClientHeight    =   8175
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11865
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   8175
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFF8F1&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   915
      Left            =   360
      Picture         =   "frmDOHSEC001.frx":0000
      ScaleHeight     =   915
      ScaleWidth      =   4920
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   150
      Width           =   4920
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จัดการชื่อระบบงาน"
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
         TabIndex        =   17
         Top             =   270
         Width           =   2535
      End
   End
   Begin SmartUI.SUIFrame SUIFrame2 
      Height          =   1890
      Left            =   405
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   5715
      Width           =   11025
      _ExtentX        =   19447
      _ExtentY        =   3334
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
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   0
         Left            =   360
         TabIndex        =   1
         Top             =   300
         Width           =   2940
         _ExtentX        =   5186
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "10"
         inputstyle      =   "7"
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
         captionwidth    =   "1500"
         caption         =   "รหัสระบบงาน :"
         captioncolor    =   16711680
         backcolor       =   -2147483633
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
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   1
         Left            =   3285
         TabIndex        =   2
         Top             =   300
         Width           =   5415
         _ExtentX        =   9551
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
         caption         =   "ชื่อระบบงาน :"
         captioncolor    =   16711680
         backcolor       =   -2147483633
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
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   2
         Left            =   360
         TabIndex        =   3
         Top             =   645
         Width           =   8340
         _ExtentX        =   14711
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
         captionwidth    =   "1500"
         caption         =   "หมายเหตุ :"
         captioncolor    =   -2147483640
         backcolor       =   -2147483633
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
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   3
         Left            =   360
         TabIndex        =   4
         Top             =   990
         Width           =   3495
         _ExtentX        =   6165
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
         captionwidth    =   "1500"
         caption         =   "ผู้สร้าง :"
         captioncolor    =   -2147483640
         backcolor       =   -2147483633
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
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   4
         Left            =   3705
         TabIndex        =   5
         Top             =   990
         Width           =   3495
         _ExtentX        =   6165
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
         captionwidth    =   "1500"
         caption         =   "วันที่สร้าง :"
         captioncolor    =   -2147483640
         backcolor       =   -2147483633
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
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   5
         Left            =   360
         TabIndex        =   6
         Top             =   1335
         Width           =   3495
         _ExtentX        =   6165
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
         captionwidth    =   "1500"
         caption         =   "ผู้แก้ไข :"
         captioncolor    =   -2147483640
         backcolor       =   -2147483633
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
      Begin SmartUI.SUITextCtrl txtDetail 
         Height          =   345
         Index           =   6
         Left            =   3705
         TabIndex        =   7
         Top             =   1335
         Width           =   3495
         _ExtentX        =   6165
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
         captionwidth    =   "1500"
         caption         =   "วันที่แก้ไข :"
         captioncolor    =   -2147483640
         backcolor       =   -2147483633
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
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   4275
      Left            =   405
      TabIndex        =   0
      Top             =   1350
      Width           =   11025
      _ExtentX        =   19447
      _ExtentY        =   7541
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
      Column(1)       =   "frmDOHSEC001.frx":39AD
      Column(2)       =   "frmDOHSEC001.frx":3A75
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmDOHSEC001.frx":3B19
      FormatStyle(2)  =   "frmDOHSEC001.frx":3BD5
      FormatStyle(3)  =   "frmDOHSEC001.frx":3D31
      FormatStyle(4)  =   "frmDOHSEC001.frx":3DE1
      FormatStyle(5)  =   "frmDOHSEC001.frx":3E95
      FormatStyle(6)  =   "frmDOHSEC001.frx":3F6D
      ImageCount      =   0
      PrinterProperties=   "frmDOHSEC001.frx":4025
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   390
      Left            =   400
      TabIndex        =   15
      Top             =   7665
      Width           =   11070
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "Version"
         Enabled         =   0   'False
         Height          =   360
         Index           =   4
         Left            =   3870
         MaskColor       =   &H80000012&
         TabIndex        =   20
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "หน้าหลัก"
         Height          =   360
         HelpContextID   =   1
         Index           =   3
         Left            =   9840
         MaskColor       =   &H80000012&
         TabIndex        =   13
         Top             =   30
         WhatsThisHelpID =   1
         Width           =   1170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "เพิ่ม"
         Enabled         =   0   'False
         Height          =   360
         Index           =   0
         Left            =   0
         MaskColor       =   &H80000012&
         TabIndex        =   10
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "แก้ไข"
         Enabled         =   0   'False
         Height          =   360
         Index           =   1
         Left            =   1290
         MaskColor       =   &H80000012&
         TabIndex        =   11
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "ลบ"
         Enabled         =   0   'False
         Height          =   360
         Index           =   2
         Left            =   2580
         MaskColor       =   &H80000012&
         TabIndex        =   12
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
   End
   Begin VB.Frame fraAct 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   400
      TabIndex        =   18
      Top             =   7665
      Visible         =   0   'False
      Width           =   5145
      Begin VB.CommandButton cmdAct 
         Appearance      =   0  'Flat
         Caption         =   "ตกลง"
         Height          =   360
         Index           =   0
         Left            =   0
         MaskColor       =   &H80000012&
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdAct 
         Appearance      =   0  'Flat
         Caption         =   "ยกเลิก"
         Height          =   360
         Index           =   1
         Left            =   1260
         MaskColor       =   &H80000012&
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "รายการชื่อระบบงาน"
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
      TabIndex        =   14
      Top             =   1125
      Width           =   1515
   End
End
Attribute VB_Name = "frmDOHSEC001"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME$ = "frmDOHSEC001"
Private Const OBJECT_CODE$ = "SECS002"
Private Const CN_APP_CODE& = 0
Private Const CN_APP_NAME& = 1
Private Const CN_APP_VERSION& = 2
Private Const CN_REMARK& = 3
Private Const CN_APP_ID& = 4
Private Const CN_CREATE_USER& = 5
Private Const CN_CREATE_DATETIME& = 6
Private Const CN_UPDATE_USER& = 7
Private Const CN_UPDATE_DATETIME& = 8
Private Const CN_COL_COUNT& = 9

Public tmpRow As Long
Private mLock As clsLockUI
Private m_arr As CgrdArray
Private WithEvents m_grd As CGridEX
Attribute m_grd.VB_VarHelpID = -1
Private m_lCurRow As Long
Private m_Data(0 To CN_COL_COUNT - 1) As String
Private m_FrmState As FormScreenState
Private m_FileSize As String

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
   Set col = GridEX1.Columns.Add("รหัสระบบงาน", jgexText, jgexEditTextBox)
   col.Width = 500
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("ชื่อระบบงาน", jgexText, jgexEditTextBox)
   col.Width = 1000
   col.HeaderAlignment = jgexAlignCenter
   
   Set col = GridEX1.Columns.Add("เวอร์ชั่นปัจจุบัน", jgexText, jgexEditTextBox)
   col.Width = 250
   col.HeaderAlignment = jgexAlignCenter
   
   
   Set col = GridEX1.Columns.Add("หมายเหตุ", jgexText, jgexEditTextBox)
   col.Width = 2500
   col.HeaderAlignment = jgexAlignCenter
   
   Set m_arr = New CgrdArray
   m_arr.Init CN_COL_COUNT
   Set m_grd = New CGridEX
   Call m_grd.InitObject(GridEX1, m_arr, , True)
   Theme_SetGrid m_grd

   m_grd.Rebind
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Control")
   Err.Raise gErrhandler.LastErrNo, "Init_Control", gErrhandler.LastErrMsg
End Sub


Private Sub Refresh_Detail()
On Error GoTo ErrHandle
   m_lCurRow = GridEX1.RowIndex(GridEX1.Row)
   If m_lCurRow = 0 Then
      txtDetail(0).Text = ""
      txtDetail(1).Text = ""
      txtDetail(2).Text = ""
      txtDetail(3).Text = ""
      txtDetail(4).Text = ""
      txtDetail(5).Text = ""
      txtDetail(6).Text = ""
   Else
      txtDetail(0).Text = m_arr(m_lCurRow, CN_APP_CODE)
      txtDetail(1).Text = m_arr(m_lCurRow, CN_APP_NAME)
      txtDetail(2).Text = m_arr(m_lCurRow, CN_REMARK)
      txtDetail(3).Text = m_arr(m_lCurRow, CN_CREATE_USER)
      txtDetail(4).Text = DateYMD2DMY(m_arr(m_lCurRow, CN_CREATE_DATETIME), True)
      txtDetail(5).Text = m_arr(m_lCurRow, CN_UPDATE_USER)
      txtDetail(6).Text = DateYMD2DMY(m_arr(m_lCurRow, CN_UPDATE_DATETIME), True)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Refresh_Detail")
   Err.Raise gErrhandler.LastErrNo, "Refresh_Detail", gErrhandler.LastErrMsg
End Sub

Private Function SEC_InsApp(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
   SEC_InsApp = False
   
   If Not Validate_Data(ErrMsg, ctrl) Then Exit Function
    
   'Call Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", m_Data(CN_APP_CODE), ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_NAME", m_Data(CN_APP_NAME), ErrMsg) Then Exit Function
   If Not SASC_AddValue("REMARK", m_Data(CN_REMARK), ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_InsApp", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function

   m_Data(CN_APP_ID) = g_SASC.GetValue("APP_ID")
   If Not SEC_LstApp(ErrMsg) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.ErrMsg
   End If
   
   SEC_InsApp = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_InsApp")
   Err.Raise gErrhandler.LastErrNo, "SEC_InsApp", gErrhandler.LastErrMsg
End Function

Private Function SEC_UpdApp(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
   SEC_UpdApp = False
   
   If Not Validate_Data(ErrMsg, ctrl) Then Exit Function
    
   'Call Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", m_Data(CN_APP_CODE), ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_NAME", m_Data(CN_APP_NAME), ErrMsg) Then Exit Function
   If Not SASC_AddValue("REMARK", m_Data(CN_REMARK), ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_Data(CN_APP_ID), ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_UpdApp", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function

   If Not SEC_LstApp(ErrMsg) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.ErrMsg
   End If
   
   SEC_UpdApp = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_UpdApp")
   Err.Raise gErrhandler.LastErrNo, "SEC_UpdApp", gErrhandler.LastErrMsg
End Function


Private Function SEC_DelApp(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
   SEC_DelApp = False
       
   'Call Service
   m_Data(CN_APP_ID) = m_arr(m_lCurRow, CN_APP_ID)
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_Data(CN_APP_ID), ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_DelApp", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function

   m_Data(CN_APP_ID) = g_SASC.GetValue("APP_ID")
   If Not SEC_LstApp(ErrMsg) Then
      ShowMsg ErrMsg, vbInformation, g_SASC.ErrMsg
   End If
   
   SEC_DelApp = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_DelApp")
   Err.Raise gErrhandler.LastErrNo, "SEC_DelApp", gErrhandler.LastErrMsg
End Function



Public Function SEC_LstApp(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, j As Long, n As Long, Row As Long
   Dim arr(0 To CN_COL_COUNT - 1)
   SEC_LstApp = False
   
   'Call Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_LstApp", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   m_FileSize = g_SASC.GetValue("NOTICE_MAX_FILE_SIZE")
   
   
   'Fetch data to grid buffer
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   Row = 0
   m_arr.Clear
   If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
      For i = 0 To n - 1
         arr(CN_APP_CODE) = g_SASC.GetValue("APP_CODE", i)
         arr(CN_APP_NAME) = g_SASC.GetValue("APP_NAME", i)
         arr(CN_APP_VERSION) = g_SASC.GetValue("APP_VERSION", i)
         arr(CN_REMARK) = g_SASC.GetValue("REMARK", i)
         arr(CN_APP_ID) = g_SASC.GetValue("APP_ID", i)
         arr(CN_CREATE_USER) = g_SASC.GetValue("CREATE_USER", i)
         arr(CN_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", i)
         arr(CN_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", i)
         arr(CN_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", i)
         
         If m_Data(CN_APP_ID) = arr(CN_APP_ID) Then Row = i + 1
         m_arr.Add arr
      Next i
   Else
      For i = 0 To n - 1
         arr(CN_APP_CODE) = g_SASC.GetValue("APP_CODE", i)
         arr(CN_APP_NAME) = g_SASC.GetValue("APP_NAME", i)
         arr(CN_APP_VERSION) = g_SASC.GetValue("APP_VERSION", i)
         arr(CN_REMARK) = g_SASC.GetValue("REMARK", i)
         arr(CN_APP_ID) = g_SASC.GetValue("APP_ID", i)
         arr(CN_CREATE_USER) = g_SASC.GetValue("CREATE_USER", i)
         arr(CN_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", i)
         arr(CN_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", i)
         arr(CN_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", i)
         
         If m_Data(CN_APP_ID) = arr(CN_APP_ID) Then Row = i + 1
         m_arr.Add arr
      Next i
      If Not g_LkAdminForApp.QueryData Then
         ErrMsg = g_LkAdminForApp.ErrMsg
         Exit Function
      End If
      For i = m_arr.ItemCount To 1 Step -1
         If Len(g_LkAdminForApp.Value(m_arr(i, CN_APP_ID), "APP_ID")) = 0 Then
            m_arr.Remove i
         End If
      Next i
   End If
   
   If Row = 0 Then
      If m_lCurRow > m_arr.ItemCount Then
         Row = m_arr.ItemCount
      ElseIf m_lCurRow = 0 Then
         Row = 1
      End If
   End If
   
   m_grd.Rebind
   GridEX1.MoveToRowIndex Row
   If tmpRow <> 0 Then GridEX1.Row = tmpRow
   SEC_LstApp = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_LstApp")
   Err.Raise gErrhandler.LastErrNo, "SEC_LstApp", gErrhandler.LastErrMsg
End Function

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
   'If Not SASC_CallService("SEC_GetPermission", ErrMsg, g_lTOSearch) Then Exit Function
   '#28/12/2004 OPAS
   Dim Service As String
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
      If Not SASC_AddValue("APP_ID", g_UserInfo.AppID, ErrMsg) Then Exit Function
      If Not SASC_AddValue("APP_CODE", g_UserInfo.AppCode, ErrMsg) Then Exit Function
      Service = "SEC_GetPermission"
   Else
      Service = "SEC_GetAdminPerm"
   End If
   If Not SASC_AddValue("OBJ_CODE", OBJECT_CODE, ErrMsg) Then Exit Function
   If Not SASC_CallService(Service, ErrMsg, g_lTOSearch) Then Exit Function
   
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      Select Case g_SASC.GetValue("SERVICE_CODE", i)
         Case "ADD-APP"
            cmdMain(0).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdMain(0).Enabled = cmdMain(0).Tag
            
         Case "EDIT-APP"
            cmdMain(1).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdMain(1).Enabled = cmdMain(1).Tag
                        
         Case "DELETE-APP"
            cmdMain(2).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdMain(2).Enabled = cmdMain(2).Tag
            
         Case "VERSION"
            cmdMain(4).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdMain(4).Enabled = cmdMain(4).Tag
            
      End Select
   Next i
   
   Assign_Permission = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Assign_Permission")
   Err.Raise gErrhandler.LastErrNo, "Assign_Permission", gErrhandler.LastErrMsg
End Function






Private Sub Set_FormMode(ByVal pMode As FormScreenState)
On Error GoTo ErrHandle
   Dim ctrl As Control
   m_FrmState = pMode
   Select Case pMode
      Case ssReadOnly
         fraMain.Visible = True
         fraAct.Visible = False
         For Each ctrl In txtDetail
            ctrl.Locked = True
         Next ctrl
         GridEX1.Enabled = True
         
      Case ssAddnew
         fraMain.Visible = False
         fraAct.Visible = True
         For Each ctrl In txtDetail
            ctrl.Text = ""
         Next ctrl
         txtDetail(0).Locked = False
         txtDetail(1).Locked = False
         txtDetail(2).Locked = False
         GridEX1.Enabled = False
         
      Case ssEdit
         fraMain.Visible = False
         fraAct.Visible = True
         txtDetail(0).Locked = False
         txtDetail(1).Locked = False
         txtDetail(2).Locked = False
         GridEX1.Enabled = False
         
      Case ssDelete
         fraMain.Visible = False
         fraAct.Visible = True
         For Each ctrl In txtDetail
            ctrl.Locked = True
         Next ctrl
         GridEX1.Enabled = False
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_FormMode")
   Err.Raise gErrhandler.LastErrNo, "Set_FormMode", gErrhandler.LastErrMsg
End Sub

Private Function Validate_Data(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
   Validate_Data = False
   
   'APP_ID
   If m_lCurRow > 0 Then m_Data(CN_APP_ID) = m_arr(m_lCurRow, CN_APP_ID)
   
   'APP_CODE
   m_Data(CN_APP_CODE) = Trim(txtDetail(0).Text)
   If Not Validate_Range(m_Data(CN_APP_CODE), 1, 10, "รหัสระบบงาน", ErrMsg) Then
      Set ctrl = txtDetail(0)
      mLock.UnlockUI
      txtDetail(0).SetFocus
      Exit Function
   End If
   
   'APP_NAME
   m_Data(CN_APP_NAME) = Trim(txtDetail(1).Text)
   If Not Validate_Range(m_Data(CN_APP_NAME), 1, 250, "ชื่อระบบงาน", ErrMsg) Then
      Set ctrl = txtDetail(1)
      mLock.UnlockUI
      txtDetail(1).SetFocus
      Exit Function
   End If
   
   'Remark
   m_Data(CN_REMARK) = Trim$(txtDetail(2).Text)
   
   Validate_Data = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function


Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim ctrl As Control
   Dim s As String
   Dim ErrMsg As String
   Dim r As Boolean

   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0 'OK
         If m_FrmState = ssAddnew Then
            r = SEC_InsApp(s, ctrl)
         ElseIf m_FrmState = ssEdit Then
            r = SEC_UpdApp(s, ctrl)
         ElseIf m_FrmState = ssDelete Then
            r = SEC_DelApp(s, ctrl)
         End If
         If r Then
            Set_FormMode ssReadOnly
            If Not SEC_LstApp(s) Then
               ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
            End If
         Else
            ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
            
         End If
         
         'SEC_Application
         Set g_LkApp.CAppSvrObj = g_SASC
         g_LkApp.ServiceName = "SEC_LstApp"
         g_LkApp.Input_Clear
         g_LkApp.Input_Add "USER_ID", g_UserInfo.UserID
         g_LkApp.Input_Add "USER_NAME", g_UserInfo.UserName
         g_LkApp.Output_Clear
         g_LkApp.Output_Add "APP_ID"
         g_LkApp.Output_Add "APP_CODE"
         g_LkApp.Output_Add "APP_NAME"
         g_LkApp.Key_Clear
         g_LkApp.Key_Add "APP_ID"
         If Not g_LkApp.QueryData Then
            ErrMsg = g_LkApp.ErrMsg
         End If
      Case 1 'Cancel
         Set_FormMode ssReadOnly
         Refresh_Detail
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAct_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMain_Click(Index As Integer)
On Error GoTo ErrHandle
Dim frm As frmDOHSEC001_2
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0 'Add
         Set_FormMode ssAddnew
         If Not mLock Is Nothing Then mLock.UnlockUI
         txtDetail(0).SetFocus
         
      Case 1 'Edit
         If m_lCurRow = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0031, "ระบบงาน"), vbInformation
         Else
            Set_FormMode ssEdit
            If Not mLock Is Nothing Then mLock.UnlockUI
            txtDetail(0).SetFocus
         End If
         
      Case 2 'Delete
         If m_lCurRow = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0031, "ระบบงาน"), vbInformation
         Else
            Set_FormMode ssDelete
         End If
         
      Case 3 'Exit
         If Not mLock Is Nothing Then mLock.UnlockUI
         Unload Me
         Exit Sub
         
      Case 4 'Version
         If m_lCurRow = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0031, "ระบบงาน"), vbInformation
         Else
            Set frm = New frmDOHSEC001_2
            Set frm.m_Parent = Me
            frm.AppID = m_arr(m_lCurRow, CN_APP_ID)
            frm.AppCode = m_arr(m_lCurRow, CN_APP_CODE)
            frm.AppName = m_arr(m_lCurRow, CN_APP_NAME)
            frm.GridRow = m_lCurRow
            frm.MaxFileSize = m_FileSize
            OpenFormChild frm
            Unload Me
            mLock.UnlockUI
         End If
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMain_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim s As String
   
   Set mLock = New clsLockUI
   mLock.Init Me
   Theme_SetForm Me
   Call Init_Control
   If Not Assign_Permission(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   If Not SEC_LstApp(s) Then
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
   Set m_arr = Nothing
   Set m_grd = Nothing
   RestoreStatus
   Set frmDOHSEC001 = Nothing
   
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

