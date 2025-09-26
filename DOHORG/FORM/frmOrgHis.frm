VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmOrgHis 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ประวัติการเปลี่ยน"
   ClientHeight    =   6105
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10455
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6105
   ScaleWidth      =   10455
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdOK 
      Appearance      =   0  'Flat
      Caption         =   "ตกลง"
      Default         =   -1  'True
      Height          =   360
      Left            =   4620
      MaskColor       =   &H80000012&
      TabIndex        =   11
      Top             =   5595
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   2310
      Left            =   225
      TabIndex        =   13
      Top             =   495
      Width           =   10005
      _ExtentX        =   17648
      _ExtentY        =   4075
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
      Column(1)       =   "frmOrgHis.frx":0000
      Column(2)       =   "frmOrgHis.frx":00C8
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmOrgHis.frx":016C
      FormatStyle(2)  =   "frmOrgHis.frx":0228
      FormatStyle(3)  =   "frmOrgHis.frx":0384
      FormatStyle(4)  =   "frmOrgHis.frx":0434
      FormatStyle(5)  =   "frmOrgHis.frx":04E8
      FormatStyle(6)  =   "frmOrgHis.frx":05C0
      ImageCount      =   0
      PrinterProperties=   "frmOrgHis.frx":0678
   End
   Begin SmartUI.SUITextCtrl txtOrg 
      Height          =   345
      Index           =   0
      Left            =   195
      TabIndex        =   12
      Top             =   135
      Width           =   4230
      _ExtentX        =   7461
      _ExtentY        =   609
      enabled         =   "False"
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
      captionwidth    =   "1000"
      caption         =   "หน่วยงาน :"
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
   Begin SmartUI.SUIFrame fraDetail 
      Height          =   2520
      Index           =   1
      Left            =   240
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   2895
      Width           =   10005
      _ExtentX        =   17648
      _ExtentY        =   4445
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   ""
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   8421504
      bordercolor1    =   0
      bordercolor2    =   16777215
      bordercolor3    =   16777215
      backcolor       =   16777215
      backstyle       =   1
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   345
         Index           =   7
         Left            =   660
         TabIndex        =   7
         Top             =   1665
         Width           =   3675
         _ExtentX        =   6482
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
         captionwidth    =   "1600"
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
         textcolor       =   -2147483640
         textbackcolor   =   -2147483643
         textdisablefgcolor=   -2147483645
         textdisablebkcolor=   14737632
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483640
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   285
         Index           =   8
         Left            =   4335
         TabIndex        =   8
         Top             =   1665
         Width           =   3135
         _ExtentX        =   5530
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
         textcolor       =   -2147483640
         textbackcolor   =   -2147483643
         textdisablefgcolor=   -2147483645
         textdisablebkcolor=   14737632
         textlockedcolor =   -2147483643
         textalignment   =   2
         bordercolor     =   -2147483640
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   345
         Index           =   9
         Left            =   660
         TabIndex        =   9
         Top             =   2010
         Width           =   3675
         _ExtentX        =   6482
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
         captionwidth    =   "1600"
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
         textcolor       =   -2147483640
         textbackcolor   =   -2147483643
         textdisablefgcolor=   -2147483645
         textdisablebkcolor=   14737632
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483640
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   285
         Index           =   10
         Left            =   4335
         TabIndex        =   10
         Top             =   2010
         Width           =   3135
         _ExtentX        =   5530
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
         textcolor       =   -2147483640
         textbackcolor   =   -2147483643
         textdisablefgcolor=   -2147483645
         textdisablebkcolor=   14737632
         textlockedcolor =   -2147483643
         textalignment   =   2
         bordercolor     =   -2147483640
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   345
         Index           =   2
         Left            =   660
         TabIndex        =   2
         Top             =   630
         Width           =   2145
         _ExtentX        =   3784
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
         captionwidth    =   "1600"
         caption         =   "รหัสหน่วยงาน :"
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
         textcolor       =   -2147483640
         textbackcolor   =   -2147483643
         textdisablefgcolor=   -2147483640
         textdisablebkcolor=   14737632
         textlockedcolor =   -2147483643
         textalignment   =   2
         bordercolor     =   -2147483640
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   285
         Index           =   3
         Left            =   2805
         TabIndex        =   3
         Top             =   630
         Width           =   495
         _ExtentX        =   873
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
         captionwidth    =   "0"
         caption         =   "รหัสย่อย "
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
         textcolor       =   -2147483640
         textbackcolor   =   -2147483643
         textdisablefgcolor=   -2147483641
         textdisablebkcolor=   14737632
         textlockedcolor =   -2147483643
         textalignment   =   2
         bordercolor     =   -2147483640
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   345
         Index           =   5
         Left            =   660
         TabIndex        =   5
         Top             =   975
         Width           =   5235
         _ExtentX        =   9234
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
         captionwidth    =   "1600"
         caption         =   "สังกัด :"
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
         textcolor       =   -2147483640
         textbackcolor   =   -2147483643
         textdisablefgcolor=   -2147483645
         textdisablebkcolor=   14737632
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483640
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   345
         Index           =   6
         Left            =   660
         TabIndex        =   6
         Top             =   1320
         Width           =   8610
         _ExtentX        =   15187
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
         captionwidth    =   "1600"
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
         textcolor       =   -2147483640
         textbackcolor   =   -2147483643
         textdisablefgcolor=   -2147483645
         textdisablebkcolor=   14737632
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483640
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   345
         Index           =   4
         Left            =   3300
         TabIndex        =   4
         Top             =   630
         Width           =   5970
         _ExtentX        =   10530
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
         captionwidth    =   "1600"
         caption         =   "ชื่อหน่วยงาน :"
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
         textcolor       =   -2147483640
         textbackcolor   =   -2147483643
         textdisablefgcolor=   -2147483645
         textdisablebkcolor=   14737632
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483640
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   345
         Index           =   0
         Left            =   660
         TabIndex        =   0
         Top             =   285
         Width           =   3675
         _ExtentX        =   6482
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
         captionwidth    =   "1600"
         caption         =   "เริ่มต้น :"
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
         textcolor       =   -2147483640
         textbackcolor   =   -2147483643
         textdisablefgcolor=   -2147483645
         textdisablebkcolor=   14737632
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483640
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin SmartUI.SUITextCtrl txtInfo 
         Height          =   285
         Index           =   1
         Left            =   4335
         TabIndex        =   1
         Top             =   285
         Width           =   3135
         _ExtentX        =   5530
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
         captionwidth    =   "1200"
         caption         =   "สิ้นสุด :"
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
         textcolor       =   -2147483640
         textbackcolor   =   -2147483643
         textdisablefgcolor=   -2147483645
         textdisablebkcolor=   14737632
         textlockedcolor =   -2147483643
         textalignment   =   2
         bordercolor     =   -2147483640
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
   End
End
Attribute VB_Name = "frmOrgHis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "frmOrgHis"

Private mLock As clsLockUI
Private m_grdarr As CgrdArray
Private WithEvents m_grdex As CGridEX
Attribute m_grdex.VB_VarHelpID = -1
Private m_OldMP As Long
Public RetVal As eRetValue

Public OrgID As String
Public OrgName As String

Private Const CN_START_DATE = 0
Private Const CN_END_DATE = 1
Private Const CN_ORG_CODE_EX = 2
Private Const CN_ORG_NAME = 3
Private Const CN_REMARK = 4
Private Const CN_ORG_ID_PARENT = 5
Private Const CN_CREATE_USER = 6
Private Const CN_CREATE_DATETIME = 7
Private Const CN_UPDATE_USER = 8
Private Const CN_UPDATE_DATETIME = 9
Private Const CN_ORG_ID = 10
Private Const CN_ORG_CODE = 11
Private Const CN_ORG_SUBCODE = 12
Private Const CN_COL_COUNT = 13

Private Sub init_grid()
On Error GoTo ErrHandle
Dim col As JSColumn

   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = False
   
   GridEX1.Columns.Clear
   Set col = GridEX1.Columns.Add("วันที่เริ่ม", jgexText, jgexEditTextBox)
   col.Width = 600
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   
   Set col = GridEX1.Columns.Add("วันที่สิ้นสุด", jgexText, jgexEditTextBox)
   col.Width = 600
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   
   Set col = GridEX1.Columns.Add("รหัสหน่วยงาน/รหัสย่อย", jgexText, jgexEditTextBox)
   col.Width = 800
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   
   Set col = GridEX1.Columns.Add("ชื่อหน่วยงาน", jgexText, jgexEditTextBox)
   col.Width = 1200
   col.HeaderAlignment = jgexAlignCenter
   
   Set col = GridEX1.Columns.Add("หมายเหตุ", jgexText, jgexEditTextBox)
   col.Width = 800
   col.HeaderAlignment = jgexAlignCenter
   
   
   Set m_grdarr = New CgrdArray
   m_grdarr.Init (CN_COL_COUNT)
   Set m_grdex = New CGridEX
   Call m_grdex.InitObject(GridEX1, m_grdarr, , False)
   m_grdex.ColumnFormat(1) = cfDate
   m_grdex.ColumnFormat(2) = cfDate
   Theme_SetGrid m_grdex
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Grid")
   Err.Raise gErrhandler.LastErrNo, "Init_Grid", gErrhandler.LastErrMsg
End Sub

Private Function Load_History(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long
   Dim arr(0 To CN_COL_COUNT - 1) As String
   
   Load_History = False
   
   
   If Not SASC_AddValue("USER_ID", CStr(g_UserInfo.UserID), ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("ORG_ID", OrgID, ErrMsg) Then Exit Function
      
   'Call service
   If Not SASC_CallService("ORG_LstOrgHis", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   m_grdarr.Clear
   For i = 0 To n - 1
      arr(CN_START_DATE) = g_SASC.GetValue("START_DATE", i)
      arr(CN_END_DATE) = g_SASC.GetValue("END_DATE", i)
      If arr(CN_END_DATE) = "2999-12-31" Then arr(CN_END_DATE) = ""
      arr(CN_ORG_CODE_EX) = g_SASC.GetValue("ORG_CODE", i) & g_SASC.GetValue("ORG_SUBCODE", i)
      arr(CN_ORG_NAME) = g_SASC.GetValue("ORG_NAME", i)
      arr(CN_REMARK) = g_SASC.GetValue("REMARK", i)
      arr(CN_ORG_ID_PARENT) = g_SASC.GetValue("ORG_ID_PARENT", i)
      arr(CN_CREATE_USER) = g_SASC.GetValue("CREATE_USER", i)
      arr(CN_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", i)
      arr(CN_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", i)
      arr(CN_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", i)
      arr(CN_ORG_ID) = g_SASC.GetValue("ORG_ID", i)
      arr(CN_ORG_CODE) = g_SASC.GetValue("ORG_CODE", i)
      arr(CN_ORG_SUBCODE) = g_SASC.GetValue("ORG_SUBCODE", i)
      Call m_grdarr.Add(arr)
   Next i
   m_grdex.Rebind
   
   Load_History = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Load_History")
   Err.Raise gErrhandler.LastErrNo, "Load_History", gErrhandler.LastErrMsg
End Function

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Activate()
On Error GoTo ErrHandle
Static f As Integer
   Dim i As Integer
   Dim s As String
   
   If f = 0 Then
      f = 1
            
      If Not Load_History(s) Then
         Screen.MousePointer = vbDefault
         ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
      End If
      Screen.MousePointer = vbDefault
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   mLock.Init Me
   m_OldMP = Screen.MousePointer
   Theme_SetForm Me
   init_grid
   txtOrg(0).Text = OrgName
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
   Set mLock = Nothing
   Set m_grdarr = Nothing
   Set m_grdex = Nothing
   Screen.MousePointer = m_OldMP
   Set frmOrgHis = Nothing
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
   Dim Row As Long
   
   Row = GridEX1.RowIndex(GridEX1.Row)
   If Row <= 0 Then
      txtInfo(0).Text = ""
      txtInfo(1).Text = ""
      txtInfo(2).Text = ""
      txtInfo(3).Text = ""
      txtInfo(4).Text = ""
      txtInfo(5).Text = ""
      txtInfo(6).Text = ""
      txtInfo(7).Text = ""
      txtInfo(8).Text = ""
      txtInfo(9).Text = ""
      txtInfo(10).Text = ""
      Exit Sub
   End If
   txtInfo(0).Text = DateYMD2DMY(m_grdarr(Row, CN_START_DATE), True)
   txtInfo(1).Text = DateYMD2DMY(m_grdarr(Row, CN_END_DATE), True)
   txtInfo(2).Text = m_grdarr(Row, CN_ORG_CODE)
   txtInfo(3).Text = m_grdarr(Row, CN_ORG_SUBCODE)
   txtInfo(4).Text = m_grdarr(Row, CN_ORG_NAME)
   txtInfo(5).Text = g_LkOrg(m_grdarr(Row, CN_ORG_ID_PARENT), "ORG_NAME")
   txtInfo(6).Text = m_grdarr(Row, CN_REMARK)
   txtInfo(7).Text = m_grdarr(Row, CN_CREATE_USER)
   txtInfo(8).Text = DateYMD2DMY(m_grdarr(Row, CN_CREATE_DATETIME), True)
   txtInfo(9).Text = m_grdarr(Row, CN_UPDATE_USER)
   txtInfo(10).Text = DateYMD2DMY(m_grdarr(Row, CN_UPDATE_DATETIME), True)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


