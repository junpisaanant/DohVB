VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmDOHSEC003 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "จัดการกลุ่มผู้ใช้และสิทธิ์"
   ClientHeight    =   8175
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11865
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8175
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin SmartUI.SUIFrame SUIFrame1 
      Height          =   2580
      Left            =   405
      TabIndex        =   23
      Top             =   4950
      Width           =   4845
      _ExtentX        =   8546
      _ExtentY        =   4551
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
      Begin SmartUI.SUITextCtrl txtGroup 
         Height          =   345
         Index           =   0
         Left            =   180
         TabIndex        =   2
         Top             =   300
         Width           =   4290
         _ExtentX        =   7567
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
         caption         =   "ชื่อกลุ่มผู้ใช้ :"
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
      Begin SmartUI.SUITextCtrl txtGroup 
         Height          =   345
         Index           =   1
         Left            =   180
         TabIndex        =   3
         Top             =   645
         Width           =   4290
         _ExtentX        =   7567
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
      Begin SmartUI.SUITextCtrl txtGroup 
         Height          =   345
         Index           =   2
         Left            =   180
         TabIndex        =   4
         Top             =   990
         Width           =   3720
         _ExtentX        =   6562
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
      Begin SmartUI.SUITextCtrl txtGroup 
         Height          =   345
         Index           =   3
         Left            =   180
         TabIndex        =   5
         Top             =   1335
         Width           =   3720
         _ExtentX        =   6562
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
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtGroup 
         Height          =   345
         Index           =   4
         Left            =   180
         TabIndex        =   6
         Top             =   1680
         Width           =   3720
         _ExtentX        =   6562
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
      Begin SmartUI.SUITextCtrl txtGroup 
         Height          =   345
         Index           =   5
         Left            =   180
         TabIndex        =   7
         Top             =   2025
         Width           =   3720
         _ExtentX        =   6562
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
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   5445
      Top             =   2070
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   255
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   6
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDOHSEC003.frx":0000
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDOHSEC003.frx":04B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDOHSEC003.frx":0A08
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDOHSEC003.frx":0EBC
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDOHSEC003.frx":1370
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmDOHSEC003.frx":18C4
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFF8F1&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   960
      Left            =   405
      Picture         =   "frmDOHSEC003.frx":1D78
      ScaleHeight     =   960
      ScaleWidth      =   4920
      TabIndex        =   21
      TabStop         =   0   'False
      Top             =   150
      Width           =   4920
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จัดการกลุ่มผู้ใช้และสิทธิ์"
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
         TabIndex        =   22
         Top             =   270
         Width           =   3150
      End
   End
   Begin VB.CommandButton cmdPerm 
      Appearance      =   0  'Flat
      Caption         =   "จัดเก็บ"
      Enabled         =   0   'False
      Height          =   360
      Index           =   1
      Left            =   6120
      MaskColor       =   &H80000012&
      TabIndex        =   15
      Top             =   7620
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin MSComctlLib.TreeView tvGroupPerm 
      Height          =   7140
      Left            =   6135
      TabIndex        =   14
      Top             =   405
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   12594
      _Version        =   393217
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      ImageList       =   "ImageList1"
      BorderStyle     =   1
      Appearance      =   1
   End
   Begin VB.CommandButton cmdExit 
      Appearance      =   0  'Flat
      Caption         =   "หน้าหลัก"
      Height          =   360
      Left            =   10140
      MaskColor       =   &H80000012&
      TabIndex        =   16
      Top             =   7620
      WhatsThisHelpID =   1
      Width           =   1170
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2865
      Left            =   405
      TabIndex        =   1
      Top             =   1785
      Width           =   4845
      _ExtentX        =   8546
      _ExtentY        =   5054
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
      Column(1)       =   "frmDOHSEC003.frx":5B0F
      Column(2)       =   "frmDOHSEC003.frx":5BD7
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmDOHSEC003.frx":5C7B
      FormatStyle(2)  =   "frmDOHSEC003.frx":5D37
      FormatStyle(3)  =   "frmDOHSEC003.frx":5E93
      FormatStyle(4)  =   "frmDOHSEC003.frx":5F43
      FormatStyle(5)  =   "frmDOHSEC003.frx":5FF7
      FormatStyle(6)  =   "frmDOHSEC003.frx":60CF
      ImageCount      =   0
      PrinterProperties=   "frmDOHSEC003.frx":6187
   End
   Begin VB.Frame fraGroup 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   405
      TabIndex        =   19
      Top             =   7620
      Width           =   5145
      Begin VB.CommandButton cmdPerm 
         Appearance      =   0  'Flat
         Caption         =   "รายชื่อผู้ใช้"
         Enabled         =   0   'False
         Height          =   360
         Index           =   0
         Left            =   3795
         MaskColor       =   &H80000012&
         TabIndex        =   11
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdGroup 
         Appearance      =   0  'Flat
         Caption         =   "เพิ่ม"
         Enabled         =   0   'False
         Height          =   360
         Index           =   0
         Left            =   0
         MaskColor       =   &H80000012&
         TabIndex        =   8
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdGroup 
         Appearance      =   0  'Flat
         Caption         =   "แก้ไข"
         Enabled         =   0   'False
         Height          =   360
         Index           =   1
         Left            =   1260
         MaskColor       =   &H80000012&
         TabIndex        =   9
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdGroup 
         Appearance      =   0  'Flat
         Caption         =   "ลบ"
         Enabled         =   0   'False
         Height          =   360
         Index           =   2
         Left            =   2520
         MaskColor       =   &H80000012&
         TabIndex        =   10
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
   End
   Begin VB.Frame fraAct 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   405
      TabIndex        =   20
      Top             =   7620
      Visible         =   0   'False
      Width           =   5145
      Begin VB.CommandButton cmdAct 
         Appearance      =   0  'Flat
         Caption         =   "ยกเลิก"
         Height          =   360
         Index           =   1
         Left            =   1260
         MaskColor       =   &H80000012&
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdAct 
         Appearance      =   0  'Flat
         Caption         =   "ตกลง"
         Height          =   360
         Index           =   0
         Left            =   0
         MaskColor       =   &H80000012&
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
   End
   Begin DOHSEC.ucrLookupApp usrApp 
      Height          =   375
      Left            =   135
      TabIndex        =   0
      Top             =   1170
      Width           =   5865
      _ExtentX        =   10345
      _ExtentY        =   661
      clr_bk          =   16777215
      caption         =   "ชื่อระบบงาน :"
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "รายละเอียด"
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
      Left            =   405
      TabIndex        =   18
      Top             =   1545
      Width           =   1725
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "สิทธิ์การใช้งานของกลุ่ม"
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
      Index           =   1
      Left            =   6060
      TabIndex        =   17
      Top             =   150
      Width           =   2310
   End
End
Attribute VB_Name = "frmDOHSEC003"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME$ = "frmDOHSEC003"
Private Const OBJECT_CODE$ = "SECS004"
Private mLock As clsLockUI
Private m_GroupPerm As CgrdArray
Private m_arr As CgrdArray
Private WithEvents m_grd As CGridEX
Attribute m_grd.VB_VarHelpID = -1
Private m_OldAppID As String
Private m_APP_ID As String
Private m_APP_CODE As String
Private m_lCurRow As Long
Private m_GROUP_ID As String
Private m_eMode As FormScreenState
Private m_bAddUsrGrp As Boolean
Private m_bRemoveUsrGrp As Boolean
Private m_lChkMr As Long
Private m_bGroupEdit As Boolean

Private Const CN_GROUP_NAME = 0
Private Const CN_GROUP_ID = 1
Private Const CN_REMARK = 2
Private Const CN_CREATE_USER = 3
Private Const CN_CREATE_DATETIME = 4
Private Const CN_UPDATE_USER = 5
Private Const CN_UPDATE_DATETIME = 6
Private Const CN_COL_COUNT = 7

Private Const GP_OBJ_ID = 0
Private Const GP_SERVICE_ID = 1
Private Const GP_SERVICE_CODE = 2
Private Const GP_SERVICE_NAME = 3
Private Const GP_OBJ_CODE = 4
Private Const GP_OBJ_NAME = 5
Private Const GP_STATUS = 6
Private Const GP_COL_COUNT = 7

Private Const CHK_UNCHECK = 1
Private Const CHK_CHECKED = 2
Private Const CHK_MULTI = 3
Public Property Get ObjCode()
On Error GoTo ErrHandle
   ObjCode = OBJECT_CODE
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ObjCode")
   Err.Raise gErrhandler.LastErrNo, "PropGet_ObjCode", gErrhandler.LastErrMsg
End Property
Private Function Assign_Permission(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim Service As String, s As String
   Dim i As Long, n As Long
   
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
   
   'Call service
   If Not SASC_CallService(Service, ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      'Debug.Print g_SASC.GetValue("SERVICE_CODE", i), g_SASC.GetValue("STATUS", i)
      Select Case g_SASC.GetValue("SERVICE_CODE", i)
         
         Case "ADD-GROUP"
            cmdGroup(0).Tag = IIf(g_SASC.GetValue("STATUS", i) = SERVICE_ENABLE, True, False)
                        
         Case "EDIT-GROUP"
            cmdGroup(1).Tag = IIf(g_SASC.GetValue("STATUS", i) = SERVICE_ENABLE, True, False)
            
            
         Case "DELETE-GROUP"
            cmdGroup(2).Tag = IIf(g_SASC.GetValue("STATUS", i) = SERVICE_ENABLE, True, False)
                       
         Case "LIST-USER-GROUP"
            cmdPerm(0).Tag = IIf(g_SASC.GetValue("STATUS", i) = SERVICE_ENABLE, True, False)
            'cmdPerm(0).Enabled = cmdPerm(0).Tag
            
         Case "EDIT-GROUP-PERM"
            cmdPerm(1).Tag = IIf(g_SASC.GetValue("STATUS", i) = SERVICE_ENABLE, True, False)
            'cmdPerm(1).Enabled = cmdPerm(1).Tag
            
         Case "ADD-USER-TO-GROUP"
            m_bAddUsrGrp = IIf(g_SASC.GetValue("STATUS", i) = SERVICE_ENABLE, True, False)
            
         Case "REMOVE-USER-GROUP"
            m_bRemoveUsrGrp = IIf(g_SASC.GetValue("STATUS", i) = SERVICE_ENABLE, True, False)
      End Select
   Next i
   
   If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
      'cmdApp.Enabled = True
      usrApp.Enabled = True
   Else
      If g_LkAdminForApp.Count = 1 Then
         'cmdApp.Enabled = False
         usrApp.Enabled = False
         m_APP_ID = g_LkAdminForApp.ValueEx(0, "APP_ID")
         m_APP_CODE = g_LkAdminForApp.ValueEx(0, "APP_CODE")
         If Not usrApp.GetApp(s, m_APP_ID) Then
            ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
         Else
            If Not SEC_LstGroup(m_APP_ID, ErrMsg) Then
               ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
            End If
         End If
      Else
         'cmdApp.Enabled = True
         usrApp.Enabled = True
      End If
   End If
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Assign_Permission")
   Err.Raise gErrhandler.LastErrNo, "Assign_Permission", gErrhandler.LastErrMsg
End Function


Private Function Group_Add(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim s As String
      
   Group_Add = False
   
   s = Trim$(txtGroup(0).Text)
   If Len(s) = 0 Then
      ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0031, "ชื่อกลุ่มผู้ใช้")
      Exit Function
   End If
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_APP_ID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("GROUP_NAME", s, ErrMsg) Then Exit Function
   If Not SASC_AddValue("REMARK", txtGroup(1).Text, ErrMsg) Then Exit Function
   
   'Call service
   If Not SASC_CallService("SEC_InsGroup", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   m_GROUP_ID = g_SASC.GetValue("GROUP_ID")
   
   'Refresh Group Grid
   If Not SEC_LstGroup(m_APP_ID, s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   Call Group_RefreshInfo
   
   Group_Add = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Group_Add")
   Err.Raise gErrhandler.LastErrNo, "Group_Add", gErrhandler.LastErrMsg
End Function

Private Function GroupPerm_Update(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim s As String
   Dim n As Long
   Dim nodex As MSComctlLib.Node
   
   GroupPerm_Update = False
   
   If m_lCurRow = 0 Then
      ErrMsg = MSG_SEC_ERR_0004
      Exit Function
   End If
   If m_APP_CODE = APP_CODE And m_arr(m_lCurRow, CN_GROUP_NAME) = DEFAULT_GROUP_ADMIN And g_UserInfo.UserID <> 1 Then
      ErrMsg = Format_MSG(MSG_SEC_ERR_0005, DEFAULT_GROUP_ADMIN, usrApp.APP_NAME)
      Exit Function
   End If
   'If m_APP_CODE = APP_CODE And m_arr(m_lCurRow, CN_GROUP_NAME) = DEFAULT_GROUP_USER Then
   If m_APP_CODE = APP_CODE And (Not m_bGroupEdit) Then
      ErrMsg = Format_MSG(MSG_SEC_ERR_0005, DEFAULT_GROUP_USER, usrApp.APP_NAME)
      Exit Function
   End If
   
   'Input
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("GROUP_ID", m_arr(m_lCurRow, CN_GROUP_ID), ErrMsg) Then Exit Function
   n = 0
   For Each nodex In tvGroupPerm.Nodes
      If InStr(nodex.Key, "S") > 0 And (nodex.Image = CHK_CHECKED) Then
         If Not SASC_AddValue("SERVICE_ID", m_GroupPerm(val(nodex.Tag), GP_SERVICE_ID), ErrMsg, n) Then Exit Function
         n = n + 1
      End If
   Next nodex
   If Not SASC_AddValue("RECORD_COUNT", CStr(n), ErrMsg) Then Exit Function
   'Call service
   If Not SASC_CallService("SEC_UpdGroupPerm", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   'Refresh Group Grid
   If Not SEC_LstGroupPerm(m_APP_ID, m_lCurRow, s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   GroupPerm_Update = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GroupPerm_Update")
   Err.Raise gErrhandler.LastErrNo, "GroupPerm_Update", gErrhandler.LastErrMsg
End Function


Private Function Group_Edit(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim s As String
   
   Group_Edit = False
   s = Trim$(txtGroup(0).Text)
   If Len(s) = 0 Then
      ErrMsg = ERR_FormatMsg(MSG_SEC_ERR_0031, "ชื่อกลุ่มผู้ใช้")
      Exit Function
   End If
   
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("GROUP_ID", m_arr(m_lCurRow, CN_GROUP_ID), ErrMsg) Then Exit Function
   If Not SASC_AddValue("GROUP_NAME", s, ErrMsg) Then Exit Function
   If Not SASC_AddValue("REMARK", txtGroup(1).Text, ErrMsg) Then Exit Function
   
   'Call service
   If Not SASC_CallService("SEC_UpdGroup", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   'Refresh Group Grid
   If Not SEC_LstGroup(m_APP_ID, s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   Group_Edit = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Group_Edit")
   Err.Raise gErrhandler.LastErrNo, "Group_Edit", gErrhandler.LastErrMsg
End Function


Private Function Group_Delete(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim s As String
   
   Group_Delete = False
   
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("GROUP_ID", m_arr(m_lCurRow, CN_GROUP_ID), ErrMsg) Then Exit Function
      
   'Call service
   If Not SASC_CallService("SEC_DelGroup", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   'Refresh Group Grid
   If Not SEC_LstGroup(m_APP_ID, s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   Call Group_RefreshInfo
   
   Group_Delete = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Group_Delete")
   Err.Raise gErrhandler.LastErrNo, "Group_Delete", gErrhandler.LastErrMsg
End Function



Private Sub Group_RefreshInfo()
On Error GoTo ErrHandle
   Dim s As String
   
   m_lCurRow = GridEX1.RowIndex(GridEX1.Row)
   If m_lCurRow <= 0 Then
      m_GROUP_ID = ""
      txtGroup(0).Text = ""
      txtGroup(1).Text = ""
      txtGroup(2).Text = ""
      txtGroup(3).Text = ""
      txtGroup(4).Text = ""
      txtGroup(5).Text = ""
      Exit Sub
   End If
   m_GROUP_ID = m_arr(m_lCurRow, CN_GROUP_ID)
   txtGroup(0).Text = m_arr(m_lCurRow, CN_GROUP_NAME)
   txtGroup(1).Text = m_arr(m_lCurRow, CN_REMARK)
   txtGroup(2).Text = m_arr(m_lCurRow, CN_CREATE_USER)
   txtGroup(3).Text = DateYMD2DMY(m_arr(m_lCurRow, CN_CREATE_DATETIME), True)
   txtGroup(4).Text = m_arr(m_lCurRow, CN_UPDATE_USER)
   txtGroup(5).Text = DateYMD2DMY(m_arr(m_lCurRow, CN_UPDATE_DATETIME), True)
   If Not SEC_LstGroupPerm(m_APP_ID, m_lCurRow, s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Group_RefreshInfo")
   Err.Raise gErrhandler.LastErrNo, "Group_RefreshInfo", gErrhandler.LastErrMsg
End Sub

Private Sub Init_Grid()
On Error GoTo ErrHandle
Dim col As JSColumn

   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = False
   
   GridEX1.Columns.Clear
   Set col = GridEX1.Columns.Add("ชื่อกลุ่มผู้ใช้", jgexText, jgexEditTextBox)
   col.Width = 1000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignLeft
      
   Set m_arr = New CgrdArray
   
   m_arr.Init CN_COL_COUNT
   Set m_grd = New CGridEX
   Call m_grd.InitObject(GridEX1, m_arr, , True)
   Theme_SetGrid m_grd
   m_grd.Rebind
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Grid")
   Err.Raise gErrhandler.LastErrNo, "Init_Grid", gErrhandler.LastErrMsg
End Sub

Private Sub Set_FormMode(ByVal Mode As FormScreenState)
On Error GoTo ErrHandle
   Dim txt As Control
   
   Select Case Mode
      Case ssReadOnly
         m_eMode = Mode
         'cmdApp.Enabled = True
         usrApp.Enabled = True
         fraGroup.Visible = True
         fraAct.Visible = False
         tvGroupPerm.Enabled = True
         cmdPerm(0).Enabled = cmdPerm(0).Tag
         cmdPerm(1).Enabled = cmdPerm(1).Tag
         cmdExit.Enabled = True
         txtGroup(0).Locked = True
         txtGroup(1).Locked = True
         
         GridEX1.Enabled = True
         tvGroupPerm.Enabled = True
      Case ssAddnew
         m_eMode = ssAddnew
         'cmdApp.Enabled = False
         usrApp.Enabled = False
         fraGroup.Visible = False
         fraAct.Visible = True
         tvGroupPerm.Enabled = False
         cmdPerm(0).Enabled = False
         cmdPerm(1).Enabled = False
         cmdExit.Enabled = False
         txtGroup(0).Locked = False
         txtGroup(1).Locked = False
         For Each txt In txtGroup
            txt.Text = ""
         Next txt
         
         GridEX1.Enabled = False
         tvGroupPerm.Enabled = False
      Case ssEdit
         m_eMode = ssEdit
         'cmdApp.Enabled = False
         usrApp.Enabled = False
         fraGroup.Visible = False
         fraAct.Visible = True
         tvGroupPerm.Enabled = False
         cmdPerm(0).Enabled = False
         cmdPerm(1).Enabled = False
         cmdExit.Enabled = False
         txtGroup(0).Locked = False
         txtGroup(1).Locked = False
         
         GridEX1.Enabled = False
         tvGroupPerm.Enabled = False
      Case ssDelete
         m_eMode = Mode
         'cmdApp.Enabled = True
         usrApp.Enabled = False
         fraGroup.Visible = False
         fraAct.Visible = True
         tvGroupPerm.Enabled = True
         cmdPerm(0).Enabled = False
         cmdPerm(1).Enabled = False
         cmdExit.Enabled = False
         
         txtGroup(0).Locked = True
         txtGroup(1).Locked = True
         
         GridEX1.Enabled = False
         tvGroupPerm.Enabled = False
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_FormMode")
   Err.Raise gErrhandler.LastErrNo, "Set_FormMode", gErrhandler.LastErrMsg
End Sub


Private Function SEC_LstGroup(ByVal AppID As String, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
Dim n As Long, i As Long, Row As Long
Dim arr(0 To CN_COL_COUNT - 1) As String

   SEC_LstGroup = False

   m_arr.Clear
   'Input Param
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", AppID, ErrMsg) Then Exit Function
   
   'Call service
   If Not SASC_CallService("SEC_LstGroup", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      arr(CN_GROUP_NAME) = g_SASC.GetValue("GROUP_NAME", i)
      arr(CN_GROUP_ID) = g_SASC.GetValue("GROUP_ID", i)
      arr(CN_REMARK) = g_SASC.GetValue("REMARK", i)
      arr(CN_CREATE_USER) = g_SASC.GetValue("CREATE_USER", i)
      arr(CN_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", i)
      arr(CN_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", i)
      arr(CN_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", i)
      
      If m_GROUP_ID = arr(CN_GROUP_ID) Then Row = i + 1
      
      m_arr.Add arr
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
   If n > 0 Then
      GridEX1.MoveToRowIndex m_lCurRow
   Else
      tvGroupPerm.Nodes.Clear
   End If
   SEC_LstGroup = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_LstGroup")
   Err.Raise gErrhandler.LastErrNo, "SEC_LstGroup", gErrhandler.LastErrMsg
End Function

Private Function SEC_LstGroupPerm(ByVal AppID As String, ByVal GroupRow As Long, ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim n As Long, i As Long
   Dim arr(0 To GP_COL_COUNT - 1) As String
   Dim OldObjID As String
   Dim nodex As MSComctlLib.Node, objn As MSComctlLib.Node
   
   
   SEC_LstGroupPerm = False

      
   If (val(AppID) = 1) Then
      If m_arr(GroupRow, CN_GROUP_NAME) = DEFAULT_GROUP_ADMIN Then
         If g_UserInfo.UserID = 1 Then
            m_bGroupEdit = True
            m_lChkMr = 0
         Else
            m_bGroupEdit = False
            m_lChkMr = 3
         End If
      ElseIf m_arr(GroupRow, CN_GROUP_NAME) = DEFAULT_GROUP_USER And g_UserInfo.UserID <> 1 Then
         m_bGroupEdit = False
         m_lChkMr = 3
      Else
         m_bGroupEdit = True
         m_lChkMr = 0
      End If
   Else
      m_bGroupEdit = True
      m_lChkMr = 0
   End If
   
   m_GroupPerm.Clear
   If m_OldAppID = AppID Then
      For Each nodex In tvGroupPerm.Nodes
         nodex.Image = CHK_UNCHECK + m_lChkMr
      Next nodex
   Else
      tvGroupPerm.Nodes.Clear
   End If
   
   'Input Param
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", AppID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("GROUP_ID", m_arr(GroupRow, CN_GROUP_ID), ErrMsg) Then Exit Function
      
   'Call service
   If Not SASC_CallService("SEC_LstGroupPerm", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   OldObjID = ""
   'Debug.Print "****************************************************************"
   For i = 0 To n - 1
      arr(GP_SERVICE_ID) = g_SASC.GetValue("SERVICE_ID", i)
      arr(GP_SERVICE_CODE) = g_SASC.GetValue("SERVICE_CODE", i)
      arr(GP_SERVICE_NAME) = g_SASC.GetValue("SERVICE_NAME", i)
      arr(GP_OBJ_ID) = g_SASC.GetValue("OBJ_ID", i)
      arr(GP_OBJ_CODE) = g_SASC.GetValue("OBJ_CODE", i)
      arr(GP_OBJ_NAME) = g_SASC.GetValue("OBJ_NAME", i)
      arr(GP_STATUS) = g_SASC.GetValue("STATUS", i)
      m_GroupPerm.Add arr
'   Debug.Print i, arr(GP_OBJ_ID), arr(GP_SERVICE_ID)
      If m_OldAppID <> AppID Then
         If OldObjID <> arr(GP_OBJ_ID) Then
            Set nodex = tvGroupPerm.Nodes.Add(, , "G" & arr(GP_OBJ_ID), arr(GP_OBJ_NAME), 1)
            nodex.Bold = True
            OldObjID = arr(GP_OBJ_ID)
         End If
         Set nodex = tvGroupPerm.Nodes.Add("G" & arr(GP_OBJ_ID), tvwChild, "G" & arr(GP_OBJ_ID) & "S" & arr(GP_SERVICE_ID), arr(GP_SERVICE_NAME), 1)
      Else
         Set nodex = tvGroupPerm.Nodes("G" & arr(GP_OBJ_ID) & "S" & arr(GP_SERVICE_ID))
      End If
      
      nodex.Image = IIf(arr(GP_STATUS) = "1", CHK_CHECKED + m_lChkMr, CHK_UNCHECK + m_lChkMr)
      nodex.Tag = m_GroupPerm.ItemCount
      'nodex.EnsureVisible
'      If ((nodex.Image - m_lChkMr) = CHK_CHECKED) And ((nodex.Parent.Image - m_lChkMr) <> CHK_CHECKED) Then
'         nodex.Parent.Image = CHK_CHECKED + m_lChkMr
'      End If
   Next i
   'Set Image for Object
   If tvGroupPerm.Nodes.Count > 0 Then
      Set objn = tvGroupPerm.Nodes(1).FirstSibling
      Do While True
         Set nodex = objn.Child
         n = 0
         i = 0
         Do While True
            n = n + 1
            If ((nodex.Image - m_lChkMr) = CHK_CHECKED) And ((nodex.Parent.Image - m_lChkMr) <> CHK_CHECKED) Then
               i = i + 1
            End If
            If nodex.Index = nodex.LastSibling.Index Then Exit Do
            Set nodex = nodex.Next
         Loop
         If i = 0 Then
            nodex.Parent.Image = CHK_UNCHECK + m_lChkMr
         ElseIf i = n Then
            nodex.Parent.Image = CHK_CHECKED + m_lChkMr
         Else
            nodex.Parent.Image = CHK_MULTI + m_lChkMr
         End If
         If objn.Index = objn.LastSibling.Index Then Exit Do
         Set objn = objn.Next
      Loop
   End If
   If m_OldAppID <> AppID Then
      If tvGroupPerm.Nodes.Count > 0 Then
         tvGroupPerm.Nodes(1).EnsureVisible
         tvGroupPerm.Refresh
      End If
   End If
   m_OldAppID = AppID
   SEC_LstGroupPerm = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_LstGroupPerm")
   Err.Raise gErrhandler.LastErrNo, "SEC_LstGroupPerm", gErrhandler.LastErrMsg
   Resume Next
End Function










Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim bret As Boolean
   Dim s As String
   mLock.LockUI

   Select Case Index
      Case 0 'OK
         If m_eMode = ssAddnew Then
            bret = Group_Add(s)
         ElseIf m_eMode = ssEdit Then
            bret = Group_Edit(s)
         ElseIf m_eMode = ssDelete Then
            bret = Group_Delete(s)
         End If
         
         If bret Then
            Set_FormMode ssReadOnly
         Else
            ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
            mLock.UnlockUI
            txtGroup(0).SetFocus
         End If
         
      Case 1 'Cancel
         Call Group_RefreshInfo
         Set_FormMode ssReadOnly
   End Select
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAct_Click")
   MsgBox gErrhandler.LastErrMsg
   mLock.UnlockUI
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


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

Private Sub cmdGroup_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim s As String
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Len(m_APP_ID) = 0 Then
      ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, "ระบบงาน"), vbInformation
      mLock.UnlockUI
      usrApp.SetFocus
      Exit Sub
   End If
   
   Select Case Index
      Case 0 'Add new
         Set_FormMode ssAddnew
         mLock.UnlockUI
         txtGroup(0).SetFocus
         
      Case 1 'Edit
         If m_lCurRow = 0 Then
            ShowMsg MSG_SEC_ERR_0023, vbInformation
            mLock.UnlockUI
            Exit Sub
         End If
         If m_arr(m_lCurRow, CN_GROUP_NAME) = DEFAULT_GROUP_ADMIN Or _
            m_arr(m_lCurRow, CN_GROUP_NAME) = DEFAULT_GROUP_USER Then
            ShowMsg MSG_SEC_ERR_0024, vbInformation
         Else
            Set_FormMode ssEdit
            mLock.UnlockUI
            txtGroup(0).SetFocus
         End If
         
      Case 2 'Delete
         If m_lCurRow = 0 Then
            ShowMsg MSG_SEC_ERR_0023, vbInformation
            mLock.UnlockUI
            Exit Sub
         End If
      
         If m_arr(m_lCurRow, CN_GROUP_NAME) = DEFAULT_GROUP_ADMIN Or _
            m_arr(m_lCurRow, CN_GROUP_NAME) = DEFAULT_GROUP_USER Then
            ShowMsg MSG_SEC_ERR_0025, vbInformation
         Else
            Set_FormMode ssDelete
         End If
   End Select
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdGroup_Click")
   MsgBox gErrhandler.LastErrMsg
   mLock.UnlockUI
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPerm_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim Frm As frmDOHSEC003_2
   Dim s As String
   
   mLock.LockUI
   If Len(m_APP_ID) = 0 Then
      ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, "ระบบงาน"), vbInformation
      mLock.UnlockUI
      Exit Sub
   End If
   If Index = 0 Then
      If m_lCurRow = 0 Then
         ShowMsg MSG_SEC_ERR_0026, vbInformation
      Else
         Set Frm = New frmDOHSEC003_2
         Set Frm.m_Parent = Me
         Frm.AppID = m_APP_ID
         Frm.AppName = usrApp.APP_NAME
         Frm.GroupID = m_arr(m_lCurRow, CN_GROUP_ID)
         Frm.GroupName = m_arr(m_lCurRow, CN_GROUP_NAME)
         Frm.PermAdd = m_bAddUsrGrp
         Frm.PermRemove = m_bRemoveUsrGrp
         
         mLock.UnlockUI
         OpenFormChild Frm
      End If
   ElseIf Index = 1 Then
      If m_lCurRow = 0 Then
         ShowMsg MSG_SEC_ERR_0027, vbInformation
      Else
         If GroupPerm_Update(s) Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0032, "สิทธิ์"), vbInformation
         Else
            ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
         End If
      End If
   End If
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPerm_Click")
   MsgBox gErrhandler.LastErrMsg
   mLock.UnlockUI
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
Static f As Integer
   If f = 0 Then
      f = 1
      usrApp.SetFocus
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   Dim s As String
   
   Set mLock = New clsLockUI
   mLock.Init Me
   Set m_GroupPerm = New CgrdArray
   m_GroupPerm.Init GP_COL_COUNT
   Theme_SetForm Me
   m_eMode = ssReadOnly
   Call Init_Grid
   
   If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
      If Not g_LkApp.QueryData Then
         ShowMsg g_LkApp.ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      End If
   Else
      If Not g_LkAdminForApp.QueryData Then
         ShowMsg g_LkAdminForApp.ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      End If
   End If
   
   If Assign_Permission(s) Then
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

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If (Shift And vbAltMask) And KeyCode = vbKeyF4 Then
      Unload frmMain
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set m_arr = Nothing
   Set m_grd = Nothing
   RestoreStatus
   Set frmDOHSEC003 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub




Public Property Get GetCaption()
   GetCaption = "[" & OBJECT_CODE & "]" & Me.Caption
End Property







Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call Group_RefreshInfo
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub tvGroupPerm_NodeClick(ByVal Node As MSComctlLib.Node)
On Error GoTo ErrHandle
   Dim nodex As MSComctlLib.Node
   Dim n As Long, Value As Long, i As Long

   If m_lChkMr > 0 Then Exit Sub
   mLock.LockUI
   Value = (((Node.Image - 1) Mod 2) Xor 1) + 1
   Node.Image = Value
   If Node.Children > 0 Then 'This is Object Node
      Set nodex = Node.Child.FirstSibling
      Do While True
         nodex.Image = Value

         If nodex.Index = nodex.LastSibling.Index Then Exit Do
         Set nodex = nodex.Next
      Loop
   Else 'This is Service Node
      n = 0
      i = 0
      Set nodex = Node.FirstSibling
      Do While True
         n = n + 1
         If nodex.Image = CHK_CHECKED Then i = i + 1
         If nodex.Index = nodex.LastSibling.Index Then Exit Do
         Set nodex = nodex.Next
      Loop
      If i = 0 Then
         Node.Parent.Image = CHK_UNCHECK
      ElseIf i = n Then
         Node.Parent.Image = CHK_CHECKED
      Else
         Node.Parent.Image = CHK_MULTI
      End If
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "tvGroupPerm_NodeClick")
   MsgBox gErrhandler.LastErrMsg
   mLock.UnlockUI
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub usrApp_CodeChange()
On Error GoTo ErrHandle
   Dim s As String

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If usrApp.isValidCode And Len(usrApp.APP_CODE) > 0 Then
      m_APP_ID = usrApp.APP_ID
      m_APP_CODE = usrApp.APP_CODE
      If Not SEC_LstGroup(m_APP_ID, s) Then
         ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
      End If
      cmdGroup(0).Enabled = cmdGroup(0).Tag
      cmdGroup(1).Enabled = cmdGroup(1).Tag
      cmdGroup(2).Enabled = cmdGroup(2).Tag
      cmdPerm(0).Enabled = cmdPerm(0).Tag
      cmdPerm(1).Enabled = cmdPerm(1).Tag
   Else
      m_APP_ID = ""
      m_OldAppID = ""
      m_arr.Clear
      m_grd.Rebind
      tvGroupPerm.Nodes.Clear
      cmdGroup(0).Enabled = False
      cmdGroup(1).Enabled = False
      cmdGroup(2).Enabled = False
      cmdPerm(0).Enabled = False
      cmdPerm(1).Enabled = False
   End If
   Call Group_RefreshInfo
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "usrApp_CodeChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub usrApp_Validate(Cancel As Boolean)
   If Len(usrApp.Text) = 0 Then
      usrApp.Clear
      m_APP_ID = ""
   End If
End Sub


