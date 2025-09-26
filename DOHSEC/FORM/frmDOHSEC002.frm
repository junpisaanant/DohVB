VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmDOHSEC002 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00D5F8FB&
   BorderStyle     =   0  'None
   Caption         =   "จัดการ Object"
   ClientHeight    =   8175
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12000
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   8175
   ScaleWidth      =   12000
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin DOHSEC.ucrLookupApp usrApp 
      Height          =   375
      Left            =   135
      TabIndex        =   0
      Top             =   1170
      Width           =   5370
      _ExtentX        =   9472
      _ExtentY        =   661
      clr_bk          =   16777215
      caption         =   "ชื่อระบบงาน :"
   End
   Begin SmartUI.SUIFrame fraService 
      Height          =   2610
      Left            =   5895
      TabIndex        =   29
      TabStop         =   0   'False
      Top             =   4995
      Width           =   5610
      _ExtentX        =   9895
      _ExtentY        =   4604
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   " รายละเอียด Service "
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   8421504
      bordercolor1    =   4210816
      bordercolor2    =   4210816
      bordercolor3    =   16384
      backcolor       =   16777215
      backstyle       =   1
      Begin SmartUI.SUITextCtrl txtSvc 
         Height          =   345
         Index           =   4
         Left            =   90
         TabIndex        =   17
         Top             =   1680
         Width           =   3000
         _ExtentX        =   5292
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
         captionwidth    =   "1000"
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
      Begin SmartUI.SUITextCtrl txtSvc 
         Height          =   345
         Index           =   0
         Left            =   90
         TabIndex        =   13
         Top             =   300
         Width           =   5400
         _ExtentX        =   9525
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "20"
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
         caption         =   "รหัส :"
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
      Begin SmartUI.SUITextCtrl txtSvc 
         Height          =   345
         Index           =   1
         Left            =   90
         TabIndex        =   14
         Top             =   645
         Width           =   5400
         _ExtentX        =   9525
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
         captionwidth    =   "1000"
         caption         =   "ชื่อ :"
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
      Begin SmartUI.SUITextCtrl txtSvc 
         Height          =   345
         Index           =   2
         Left            =   90
         TabIndex        =   15
         Top             =   990
         Width           =   3000
         _ExtentX        =   5292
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
         captionwidth    =   "1000"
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
      Begin SmartUI.SUITextCtrl txtSvc 
         Height          =   345
         Index           =   3
         Left            =   90
         TabIndex        =   16
         Top             =   1335
         Width           =   3000
         _ExtentX        =   5292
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
         captionwidth    =   "1000"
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
      Begin SmartUI.SUITextCtrl txtSvc 
         Height          =   345
         Index           =   5
         Left            =   90
         TabIndex        =   18
         Top             =   2025
         Width           =   3000
         _ExtentX        =   5292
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
         captionwidth    =   "1000"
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
   Begin SmartUI.SUIFrame fraObj 
      Height          =   2610
      Left            =   5895
      TabIndex        =   28
      TabStop         =   0   'False
      Top             =   1680
      Width           =   5610
      _ExtentX        =   9895
      _ExtentY        =   4604
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   " รายละเอียด Object "
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   8421504
      bordercolor1    =   4210816
      bordercolor2    =   4210816
      bordercolor3    =   16384
      backcolor       =   16777215
      backstyle       =   1
      Begin SmartUI.SUITextCtrl txtObj 
         Height          =   345
         Index           =   4
         Left            =   90
         TabIndex        =   6
         Top             =   1680
         Width           =   3000
         _ExtentX        =   5292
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
         captionwidth    =   "1000"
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
      Begin SmartUI.SUITextCtrl txtObj 
         Height          =   345
         Index           =   0
         Left            =   90
         TabIndex        =   2
         Top             =   300
         Width           =   5400
         _ExtentX        =   9525
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "20"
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
         caption         =   "รหัส :"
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
      Begin SmartUI.SUITextCtrl txtObj 
         Height          =   345
         Index           =   1
         Left            =   90
         TabIndex        =   3
         Top             =   645
         Width           =   5400
         _ExtentX        =   9525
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
         captionwidth    =   "1000"
         caption         =   "ชื่อ :"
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
      Begin SmartUI.SUITextCtrl txtObj 
         Height          =   345
         Index           =   2
         Left            =   90
         TabIndex        =   4
         Top             =   990
         Width           =   3000
         _ExtentX        =   5292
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
         captionwidth    =   "1000"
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
      Begin SmartUI.SUITextCtrl txtObj 
         Height          =   345
         Index           =   3
         Left            =   90
         TabIndex        =   5
         Top             =   1335
         Width           =   3000
         _ExtentX        =   5292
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
         captionwidth    =   "1000"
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
      Begin SmartUI.SUITextCtrl txtObj 
         Height          =   345
         Index           =   5
         Left            =   90
         TabIndex        =   7
         Top             =   2025
         Width           =   3000
         _ExtentX        =   5292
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
         captionwidth    =   "1000"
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
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFF8F1&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   960
      Left            =   360
      Picture         =   "frmDOHSEC002.frx":0000
      ScaleHeight     =   960
      ScaleWidth      =   4920
      TabIndex        =   26
      TabStop         =   0   'False
      Top             =   150
      Width           =   4920
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "จัดการ Object"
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
         TabIndex        =   27
         Top             =   270
         Width           =   1830
      End
   End
   Begin VB.CommandButton cmdExit 
      Appearance      =   0  'Flat
      Caption         =   "หน้าหลัก"
      Height          =   360
      Left            =   10335
      MaskColor       =   &H80000012&
      TabIndex        =   24
      Top             =   7700
      WhatsThisHelpID =   1
      Width           =   1170
   End
   Begin MSComctlLib.TreeView tvObjSvc 
      Height          =   5820
      Left            =   405
      TabIndex        =   1
      Top             =   1770
      Width           =   5115
      _ExtentX        =   9022
      _ExtentY        =   10266
      _Version        =   393217
      HideSelection   =   0   'False
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      BorderStyle     =   1
      Appearance      =   1
   End
   Begin VB.Frame fraSvcCmd 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   5895
      TabIndex        =   32
      Top             =   7695
      Visible         =   0   'False
      Width           =   4380
      Begin VB.CommandButton cmdSvc 
         Appearance      =   0  'Flat
         Caption         =   "ลบ"
         Enabled         =   0   'False
         Height          =   360
         Index           =   2
         Left            =   2535
         MaskColor       =   &H80000012&
         TabIndex        =   23
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdSvc 
         Appearance      =   0  'Flat
         Caption         =   "แก้ไข"
         Enabled         =   0   'False
         Height          =   360
         Index           =   1
         Left            =   1275
         MaskColor       =   &H80000012&
         TabIndex        =   22
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdSvc 
         Appearance      =   0  'Flat
         Caption         =   "เพิ่ม"
         Enabled         =   0   'False
         Height          =   360
         Index           =   0
         Left            =   0
         MaskColor       =   &H80000012&
         TabIndex        =   21
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
   End
   Begin VB.Frame fraActSvc 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   5895
      TabIndex        =   33
      Top             =   7695
      Visible         =   0   'False
      Width           =   5145
      Begin VB.CommandButton cmdActSvc 
         Appearance      =   0  'Flat
         Caption         =   "ตกลง"
         Height          =   360
         Index           =   0
         Left            =   0
         MaskColor       =   &H80000012&
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdActSvc 
         Appearance      =   0  'Flat
         Caption         =   "ยกเลิก"
         Height          =   360
         Index           =   1
         Left            =   1260
         MaskColor       =   &H80000012&
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
   End
   Begin VB.Frame fraObjCmd 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   5895
      TabIndex        =   31
      Top             =   4365
      Visible         =   0   'False
      Width           =   5145
      Begin VB.CommandButton cmdObj 
         Appearance      =   0  'Flat
         Caption         =   "ลบ"
         Enabled         =   0   'False
         Height          =   360
         Index           =   2
         Left            =   2535
         MaskColor       =   &H80000012&
         TabIndex        =   12
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdObj 
         Appearance      =   0  'Flat
         Caption         =   "แก้ไข"
         Enabled         =   0   'False
         Height          =   360
         Index           =   1
         Left            =   1275
         MaskColor       =   &H80000012&
         TabIndex        =   11
         Top             =   0
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdObj 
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
   End
   Begin VB.Frame fraActObj 
      BorderStyle     =   0  'None
      Height          =   375
      Left            =   5895
      TabIndex        =   30
      Top             =   4365
      Visible         =   0   'False
      Width           =   5145
      Begin VB.CommandButton cmdActObj 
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
      Begin VB.CommandButton cmdActObj 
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
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Object&&Service"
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
      Index           =   1
      Left            =   405
      TabIndex        =   25
      Top             =   1530
      Width           =   1305
   End
End
Attribute VB_Name = "frmDOHSEC002"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME$ = "frmDOHSEC002"
Private Const OBJECT_CODE$ = "SECS003"

Private Const OBJ_OBJ_ID& = 0
Private Const OBJ_APP_ID& = 1
Private Const OBJ_OBJ_CODE& = 2
Private Const OBJ_OBJ_NAME& = 3
Private Const OBJ_CREATE_USER& = 4
Private Const OBJ_CREATE_DATETIME& = 5
Private Const OBJ_UPDATE_USER& = 6
Private Const OBJ_UPDATE_DATETIME& = 7
Private Const OBJ_COL_COUNT& = 9

Private Const SVC_SVC_ID& = 0
Private Const SVC_OBJ_ID& = 1
Private Const SVC_SVC_CODE& = 2
Private Const SVC_SVC_NAME& = 3
Private Const SVC_CREATE_USER& = 4
Private Const SVC_CREATE_DATETIME& = 5
Private Const SVC_UPDATE_USER& = 6
Private Const SVC_UPDATE_DATETIME& = 7
Private Const SVC_COL_COUNT& = 8

Private mLock As clsLockUI
Private m_APP_ID As String
Private m_APP_CODE As String
Private m_OBJ_ID As String
Private m_SERVICE_ID As String
Private m_obj As CgrdArray
Private m_svc As CgrdArray
Private m_FrmState As FormScreenState
Private m_Mode As String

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
         Case "ADD-OBJECT"
            cmdObj(0).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdObj(0).Enabled = cmdObj(0).Tag
            
         Case "EDIT-OBJECT"
            cmdObj(1).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdObj(1).Enabled = cmdObj(1).Tag
            
         Case "DELETE-OBJECT"
            cmdObj(2).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdObj(2).Enabled = cmdObj(2).Tag
            
         Case "ADD-SERVICE"
            cmdSvc(0).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdSvc(0).Enabled = cmdSvc(0).Tag
            
         Case "EDIT-SERVICE"
            cmdSvc(1).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdSvc(1).Enabled = cmdSvc(1).Tag
            
         Case "DELETE-SERVICE"
            cmdSvc(2).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdSvc(2).Enabled = cmdSvc(2).Tag
      End Select
   Next i
   
   Assign_Permission = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Assign_Permission")
   Err.Raise gErrhandler.LastErrNo, "Assign_Permission", gErrhandler.LastErrMsg
End Function







Public Property Get ObjCode()
On Error GoTo ErrHandle
   ObjCode = OBJECT_CODE
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ObjCode")
   Err.Raise gErrhandler.LastErrNo, "PropGet_ObjCode", gErrhandler.LastErrMsg
End Property



Private Sub Refresh_Info()
On Error GoTo ErrHandle
   Dim nodex As MSComctlLib.Node
   Dim ctrl As Control
   Dim Row As Long
   
   Set nodex = tvObjSvc.SelectedItem
   If nodex Is Nothing Then
      m_OBJ_ID = ""
      m_SERVICE_ID = ""
      'Clear Object Info
      For Each ctrl In txtObj
         ctrl.Text = ""
      Next ctrl
      'Clear Service Info
      For Each ctrl In txtSvc
         ctrl.Text = ""
      Next ctrl
      
      If Not mLock Is Nothing Then mLock.UnlockUI
      Exit Sub
   End If
   
   If Left$(nodex.Key, 1) = "O" Then  'Object
      'Fill Object Info
      Row = val(nodex.Tag)
      m_OBJ_ID = m_obj(Row, OBJ_OBJ_ID)
      m_SERVICE_ID = ""
      txtObj(0).Text = m_obj(Row, OBJ_OBJ_CODE)
      txtObj(1).Text = m_obj(Row, OBJ_OBJ_NAME)
      txtObj(2).Text = m_obj(Row, OBJ_CREATE_USER)
      txtObj(3).Text = DateYMD2DMY(m_obj(Row, OBJ_CREATE_DATETIME), True)
      txtObj(4).Text = m_obj(Row, OBJ_UPDATE_USER)
      txtObj(5).Text = DateYMD2DMY(m_obj(Row, OBJ_UPDATE_DATETIME), True)
      'Clear Service Info
      For Each ctrl In txtSvc
         ctrl.Text = ""
      Next ctrl
   Else 'Service
      'Fill Object Info
      Row = val(nodex.Parent.Tag)
      m_OBJ_ID = m_obj(Row, OBJ_OBJ_ID)
      txtObj(0).Text = m_obj(Row, OBJ_OBJ_CODE)
      txtObj(1).Text = m_obj(Row, OBJ_OBJ_NAME)
      txtObj(2).Text = m_obj(Row, OBJ_CREATE_USER)
      txtObj(3).Text = DateYMD2DMY(m_obj(Row, OBJ_CREATE_DATETIME), True)
      txtObj(4).Text = m_obj(Row, OBJ_UPDATE_USER)
      txtObj(5).Text = DateYMD2DMY(m_obj(Row, OBJ_UPDATE_DATETIME), True)
      'Fill Service Info
      Row = val(nodex.Tag)
      m_SERVICE_ID = m_svc(Row, SVC_SVC_ID)
      txtSvc(0).Text = m_svc(Row, SVC_SVC_CODE)
      txtSvc(1).Text = m_svc(Row, SVC_SVC_NAME)
      txtSvc(2).Text = m_svc(Row, SVC_CREATE_USER)
      txtSvc(3).Text = DateYMD2DMY(m_svc(Row, SVC_CREATE_DATETIME), True)
      txtSvc(4).Text = m_svc(Row, SVC_UPDATE_USER)
      txtSvc(5).Text = DateYMD2DMY(m_svc(Row, SVC_UPDATE_DATETIME), True)
   End If
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Refresh_Info")
   Err.Raise gErrhandler.LastErrNo, "Refresh_Info", gErrhandler.LastErrMsg
End Sub

Private Sub Set_FormState(ByVal pState As FormScreenState, ByVal Mode As String)
On Error GoTo ErrHandle
   Dim ctrl As Control
   
   m_Mode = Mode
   m_FrmState = pState
   
   Select Case m_FrmState
      Case ssReadOnly
         'cmdApp.Enabled = True
         usrApp.Enabled = True
         tvObjSvc.Enabled = True
         
         txtObj(0).Locked = True
         txtObj(1).Locked = True
         fraObjCmd.Visible = True
         cmdObj(0).Enabled = val(cmdObj(0).Tag)
         cmdObj(1).Enabled = val(cmdObj(1).Tag)
         cmdObj(2).Enabled = val(cmdObj(2).Tag)
         fraActObj.Visible = False
         
         txtSvc(0).Locked = True
         txtSvc(1).Locked = True
         fraSvcCmd.Visible = True
         cmdSvc(0).Enabled = val(cmdSvc(0).Tag)
         cmdSvc(1).Enabled = val(cmdSvc(1).Tag)
         cmdSvc(2).Enabled = val(cmdSvc(2).Tag)
         fraActSvc.Visible = False
         
         cmdExit.Enabled = True
         
      Case ssAddnew
         'cmdApp.Enabled = False
         usrApp.Enabled = False
         tvObjSvc.Enabled = False
         tvObjSvc.Refresh
         Me.Refresh
         DoEvents
         If m_Mode = "O" Then
            For Each ctrl In txtObj
               ctrl.Text = ""
            Next ctrl
            txtObj(0).Locked = False
            txtObj(1).Locked = False
            fraObjCmd.Visible = False
            fraActObj.Visible = True
            
            txtSvc(0).Locked = True
            txtSvc(1).Locked = True
            fraSvcCmd.Visible = True
            cmdSvc(0).Enabled = False
            cmdSvc(1).Enabled = False
            cmdSvc(2).Enabled = False
            fraActSvc.Visible = False
         Else
            txtObj(0).Locked = True
            txtObj(1).Locked = True
            fraObjCmd.Visible = True
            cmdObj(0).Enabled = False
            cmdObj(1).Enabled = False
            cmdObj(2).Enabled = False
            fraActObj.Visible = False
            
            For Each ctrl In txtSvc
               ctrl.Text = ""
            Next ctrl
            txtSvc(0).Locked = False
            txtSvc(1).Locked = False
            fraSvcCmd.Visible = False
            fraActSvc.Visible = True
         End If
         cmdExit.Enabled = False
         
      Case ssEdit
         'cmdApp.Enabled = False
         usrApp.Enabled = False
         tvObjSvc.Enabled = False
         
         If m_Mode = "O" Then
            txtObj(0).Locked = False
            txtObj(1).Locked = False
            fraObjCmd.Visible = False
            fraActObj.Visible = True
            
            txtSvc(0).Locked = True
            txtSvc(1).Locked = True
            fraSvcCmd.Visible = True
            cmdSvc(0).Enabled = False
            cmdSvc(1).Enabled = False
            cmdSvc(2).Enabled = False
            fraActSvc.Visible = False
         Else
            txtObj(0).Locked = True
            txtObj(1).Locked = True
            fraObjCmd.Visible = True
            cmdObj(0).Enabled = False
            cmdObj(1).Enabled = False
            cmdObj(2).Enabled = False
            fraActObj.Visible = False
            
            txtSvc(0).Locked = False
            txtSvc(1).Locked = False
            fraSvcCmd.Visible = False
            fraActSvc.Visible = True
         End If
         
         cmdExit.Enabled = False
         
      Case ssDelete
         'cmdApp.Enabled = False
         usrApp.Enabled = False
         tvObjSvc.Enabled = False
         
         If m_Mode = "O" Then
            txtObj(0).Locked = False
            txtObj(1).Locked = False
            fraObjCmd.Visible = False
            fraActObj.Visible = True
            
            txtSvc(0).Locked = True
            txtSvc(1).Locked = True
            fraSvcCmd.Visible = True
            cmdSvc(0).Enabled = False
            cmdSvc(1).Enabled = False
            cmdSvc(2).Enabled = False
            fraActSvc.Visible = False
         Else
            txtObj(0).Locked = True
            txtObj(1).Locked = True
            fraObjCmd.Visible = True
            cmdObj(0).Enabled = False
            cmdObj(1).Enabled = False
            cmdObj(2).Enabled = False
            fraActObj.Visible = False
            
            txtSvc(0).Locked = False
            txtSvc(1).Locked = False
            fraSvcCmd.Visible = False
            fraActSvc.Visible = True
         End If
         
         cmdExit.Enabled = False
   End Select
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Set_FormState")
   Err.Raise gErrhandler.LastErrNo, "Set_FormState", gErrhandler.LastErrMsg
End Sub


Private Sub cmdActObj_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim B As Boolean
   Dim s As String
   Dim ctrl As Control
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case Index
      Case 0 ' OK
         If m_FrmState = ssAddnew Then
            B = SEC_InsObj(s, ctrl)
         ElseIf m_FrmState = ssEdit Then
            B = SEC_UpdObj(s, ctrl)
         ElseIf m_FrmState = ssDelete Then
            B = SEC_DeldObj(s, ctrl)
         End If
         
         If B Then
            Set_FormState ssReadOnly, "O"
            Refresh_Info
         Else
            ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
            If Not (ctrl Is Nothing) Then
               If Not mLock Is Nothing Then mLock.UnlockUI
               ctrl.SetFocus
            End If
         End If
         
      Case 1 ' Cancel
         Set_FormState ssReadOnly, "O"
         Refresh_Info
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdActObj_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdActSvc_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim B As Boolean
   Dim s As String
   Dim ctrl As Control
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Select Case Index
      Case 0 ' OK
         If m_FrmState = ssAddnew Then
            B = SEC_InsService(s, ctrl)
         ElseIf m_FrmState = ssEdit Then
            B = SEC_UpdService(s, ctrl)
         ElseIf m_FrmState = ssDelete Then
            B = SEC_DelService(s, ctrl)
         End If
         
         If B Then
            Set_FormState ssReadOnly, "S"
            Refresh_Info
         Else
            ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
            If Not (ctrl Is Nothing) Then
               If Not mLock Is Nothing Then mLock.UnlockUI
               ctrl.SetFocus
            End If
         End If
         
      Case 1 ' Cancel
         Set_FormState ssReadOnly, "S"
         Refresh_Info
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdActSvc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdExit_Click()
   Unload Me
End Sub

Private Sub cmdObj_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0 'Add Obj
         If Len(m_APP_ID) = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, "ระบบงาน"), vbInformation
            If Not mLock Is Nothing Then mLock.UnlockUI
            usrApp.SetFocus
         Else
            Set_FormState ssAddnew, "O"
            If Not mLock Is Nothing Then mLock.UnlockUI
            txtObj(0).SetFocus
         End If
      Case 1 'Upd Obj
         If Len(m_APP_ID) = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, "ระบบงาน"), vbInformation
         ElseIf Len(m_OBJ_ID) = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, " Object"), vbInformation
         Else
            Set_FormState ssEdit, "O"
            If Not mLock Is Nothing Then mLock.UnlockUI
            txtObj(0).SetFocus
         End If
         
      Case 2 'Del Obj
         If Len(m_APP_ID) = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, "ระบบงาน"), vbInformation
         ElseIf Len(m_OBJ_ID) = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, " Object"), vbInformation
         Else
            Set_FormState ssDelete, "O"
         End If
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdObj_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSvc_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0 'Add Service
         If Len(m_APP_ID) = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, "ระบบงาน"), vbInformation
         ElseIf Len(m_OBJ_ID) = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, " Object"), vbInformation
         Else
            Set_FormState ssAddnew, "S"
            If Not mLock Is Nothing Then mLock.UnlockUI
            txtSvc(0).SetFocus
         End If
      Case 1 'Upd Service
         If Len(m_APP_ID) = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, "ระบบงาน"), vbInformation
         ElseIf Len(m_OBJ_ID) = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, " Object"), vbInformation
         ElseIf Len(m_SERVICE_ID) = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, " Service"), vbInformation
         Else
            Set_FormState ssEdit, "S"
            If Not mLock Is Nothing Then mLock.UnlockUI
            txtSvc(0).SetFocus
         End If
         
      Case 2 'Del Service
         If Len(m_APP_ID) = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, "ระบบงาน"), vbInformation
         ElseIf Len(m_OBJ_ID) = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, " Object"), vbInformation
         ElseIf Len(m_SERVICE_ID) = 0 Then
            ShowMsg ERR_FormatMsg(MSG_SEC_ERR_0034, " Service"), vbInformation
         Else
            Set_FormState ssDelete, "S"
         End If
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSvc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
Static f As Long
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
   Set m_obj = New CgrdArray
   m_obj.Init OBJ_COL_COUNT
   Set m_svc = New CgrdArray
   m_svc.Init SVC_COL_COUNT
   Theme_SetForm Me

   If g_LkAdminForApp.SgValue("ADMIN_SEC_FLAG") = "1" Then
      If Not g_LkApp.QueryData Then
         ShowMsg g_LkApp.ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      End If
   Else
      If Not g_LkAdminForApp.QueryData Then
         ShowMsg g_LkAdminForApp.ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      End If
   End If
   
   If Not Assign_Permission(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   Set_FormState ssReadOnly, "O"
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function SEC_InsObj(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
   Dim arr(0 To OBJ_COL_COUNT - 1) As String
   Dim nodex As MSComctlLib.Node
   
   SEC_InsObj = False
   
   'Validate value
   arr(OBJ_OBJ_CODE) = Trim$(txtObj(0).Text)
   arr(OBJ_OBJ_NAME) = Trim$(txtObj(1).Text)
   If Not Validate_Range(arr(OBJ_OBJ_CODE), 1, 20, "รหัส Object", ErrMsg) Then
      Set ctrl = txtObj(0)
      Exit Function
   End If
   
   If Not Validate_Range(arr(OBJ_OBJ_NAME), 1, 250, "ชื่อ Object", ErrMsg) Then
      Set ctrl = txtObj(1)
      Exit Function
   End If
   
   'Call Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_APP_ID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_CODE", arr(OBJ_OBJ_CODE), ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_NAME", arr(OBJ_OBJ_NAME), ErrMsg) Then Exit Function
      
   If Not SASC_CallService("SEC_InsObj", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   arr(OBJ_OBJ_ID) = g_SASC.GetValue("OBJ_ID")
   
   'Refrech data
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_APP_ID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_ID", arr(OBJ_OBJ_ID), ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_LstObj", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
         
   arr(OBJ_OBJ_CODE) = g_SASC.GetValue("OBJ_CODE", 0)
   arr(OBJ_OBJ_NAME) = g_SASC.GetValue("OBJ_NAME", 0)
   arr(OBJ_CREATE_USER) = g_SASC.GetValue("CREATE_USER", 0)
   arr(OBJ_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", 0)
   arr(OBJ_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", 0)
   arr(OBJ_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", 0)
   
   m_obj.Add arr
   
   Set nodex = tvObjSvc.Nodes.Add(, , "O" & arr(OBJ_OBJ_ID), arr(OBJ_OBJ_NAME))
   nodex.Tag = m_obj.ItemCount
   nodex.Bold = True
   mLock.UnlockUI
   nodex.Selected = True
   
   SEC_InsObj = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_InsObj")
   Err.Raise gErrhandler.LastErrNo, "SEC_InsObj", gErrhandler.LastErrMsg
End Function


Private Function SEC_InsService(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
   Dim arr(0 To SVC_COL_COUNT - 1) As String
   Dim nodex As MSComctlLib.Node
   
   SEC_InsService = False
   
   'Validate value
   arr(SVC_SVC_CODE) = Trim$(txtSvc(0).Text)
   arr(SVC_SVC_NAME) = Trim$(txtSvc(1).Text)
   If Not Validate_Range(arr(SVC_SVC_CODE), 1, 20, "รหัส Service", ErrMsg) Then
      Set ctrl = txtSvc(0)
      Exit Function
   End If
   
   If Not Validate_Range(arr(SVC_SVC_NAME), 1, 250, "ชื่อ Service", ErrMsg) Then
      Set ctrl = txtSvc(1)
      Exit Function
   End If
   
   'Call Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_ID", m_OBJ_ID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("SERVICE_CODE", arr(SVC_SVC_CODE), ErrMsg) Then Exit Function
   If Not SASC_AddValue("SERVICE_NAME", arr(SVC_SVC_NAME), ErrMsg) Then Exit Function
      
   If Not SASC_CallService("SEC_InsService", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   arr(SVC_SVC_ID) = g_SASC.GetValue("SERVICE_ID")
   
   'Refrech data
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_APP_ID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_ID", m_OBJ_ID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("SERVICE_ID", arr(SVC_SVC_ID), ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_LstService", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
         
   arr(SVC_SVC_CODE) = g_SASC.GetValue("SERVICE_CODE", 0)
   arr(SVC_SVC_NAME) = g_SASC.GetValue("SERVICE_NAME", 0)
   arr(SVC_OBJ_ID) = g_SASC.GetValue("OBJ_ID", 0)
   arr(SVC_CREATE_USER) = g_SASC.GetValue("CREATE_USER", 0)
   arr(SVC_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", 0)
   arr(SVC_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", 0)
   arr(SVC_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", 0)
   
   m_svc.Add arr
   
   Set nodex = tvObjSvc.Nodes.Add("O" & arr(SVC_OBJ_ID), tvwChild, "S" & arr(SVC_SVC_ID), arr(SVC_SVC_NAME))
   nodex.Tag = m_svc.ItemCount
   mLock.UnlockUI
   nodex.Selected = True
   
   SEC_InsService = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_InsService")
   Err.Raise gErrhandler.LastErrNo, "SEC_InsService", gErrhandler.LastErrMsg
End Function



Private Function SEC_UpdService(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
   Dim arr(0 To SVC_COL_COUNT - 1) As String
   Dim nodex As MSComctlLib.Node
   Dim Row As Long, i As Long
   
   SEC_UpdService = False
   
   'Validate value
   arr(SVC_SVC_ID) = m_SERVICE_ID
   arr(SVC_SVC_CODE) = Trim$(txtSvc(0).Text)
   arr(SVC_SVC_NAME) = Trim$(txtSvc(1).Text)
   If Not Validate_Range(arr(SVC_SVC_CODE), 1, 20, "รหัส Service", ErrMsg) Then
      Set ctrl = txtSvc(0)
      Exit Function
   End If
   
   If Not Validate_Range(arr(SVC_SVC_NAME), 1, 250, "ชื่อ Service", ErrMsg) Then
      Set ctrl = txtSvc(1)
      Exit Function
   End If
   
   'Call Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_ID", m_OBJ_ID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("SERVICE_CODE", arr(SVC_SVC_CODE), ErrMsg) Then Exit Function
   If Not SASC_AddValue("SERVICE_NAME", arr(SVC_SVC_NAME), ErrMsg) Then Exit Function
   If Not SASC_AddValue("SERVICE_ID", arr(SVC_SVC_ID), ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_UpdService", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   'Refrech data
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_APP_ID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_ID", m_OBJ_ID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("SERVICE_ID", arr(SVC_SVC_ID), ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_LstService", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
         
   arr(SVC_SVC_CODE) = g_SASC.GetValue("SERVICE_CODE", 0)
   arr(SVC_SVC_NAME) = g_SASC.GetValue("SERVICE_NAME", 0)
   arr(SVC_OBJ_ID) = g_SASC.GetValue("OBJ_ID", 0)
   arr(SVC_CREATE_USER) = g_SASC.GetValue("CREATE_USER", 0)
   arr(SVC_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", 0)
   arr(SVC_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", 0)
   arr(SVC_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", 0)
   
   Set nodex = tvObjSvc.Nodes("S" & arr(SVC_SVC_ID))
   nodex.Text = arr(OBJ_OBJ_NAME)
   Row = val(nodex.Tag)
   For i = 0 To SVC_COL_COUNT - 1
      m_svc(Row, i) = arr(i)
   Next i
   mLock.UnlockUI
   nodex.Selected = True
   
   SEC_UpdService = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_UpdService")
   Err.Raise gErrhandler.LastErrNo, "SEC_UpdService", gErrhandler.LastErrMsg
End Function

Private Function SEC_DelService(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
   Dim arr(0 To SVC_COL_COUNT - 1) As String
   Dim nodex As MSComctlLib.Node
   Dim ctrlx As Control
   
   SEC_DelService = False
   
   'Validate value
   arr(SVC_SVC_ID) = m_SERVICE_ID
   
   'Call Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("SERVICE_ID", arr(SVC_SVC_ID), ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_DelService", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   'Refrech data
   Set nodex = tvObjSvc.Nodes("S" & arr(SVC_SVC_ID))
   tvObjSvc.Nodes.Remove nodex.Index
   
   m_SERVICE_ID = ""
   'Clear Service Info
   For Each ctrlx In txtSvc
      ctrlx.Text = ""
   Next ctrlx
   
   
   SEC_DelService = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_DelService")
   Err.Raise gErrhandler.LastErrNo, "SEC_DelService", gErrhandler.LastErrMsg
End Function

Private Function SEC_UpdObj(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
   Dim arr(0 To OBJ_COL_COUNT) As String
   Dim nodex As MSComctlLib.Node
   Dim i As Long, Row As Long
   
   SEC_UpdObj = False
   
   'Validate value
   arr(OBJ_OBJ_ID) = m_OBJ_ID
   arr(OBJ_OBJ_CODE) = Trim$(txtObj(0).Text)
   arr(OBJ_OBJ_NAME) = Trim$(txtObj(1).Text)
   If Not Validate_Range(arr(OBJ_OBJ_CODE), 1, 20, "รหัส Object", ErrMsg) Then
      Set ctrl = txtObj(0)
      Exit Function
   End If
   
   If Not Validate_Range(arr(OBJ_OBJ_NAME), 1, 250, "ชื่อ Object", ErrMsg) Then
      Set ctrl = txtObj(1)
      Exit Function
   End If
   
   'Call Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_APP_ID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_CODE", arr(OBJ_OBJ_CODE), ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_NAME", arr(OBJ_OBJ_NAME), ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_ID", m_OBJ_ID, ErrMsg) Then Exit Function
      
   If Not SASC_CallService("SEC_UpdObj", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   'Refrech data
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_APP_ID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_ID", m_OBJ_ID, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_LstObj", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
            
   arr(OBJ_OBJ_CODE) = g_SASC.GetValue("OBJ_CODE", 0)
   arr(OBJ_OBJ_NAME) = g_SASC.GetValue("OBJ_NAME", 0)
   arr(OBJ_CREATE_USER) = g_SASC.GetValue("CREATE_USER", 0)
   arr(OBJ_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", 0)
   arr(OBJ_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", 0)
   arr(OBJ_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", 0)
   
   Set nodex = tvObjSvc.Nodes("O" & arr(OBJ_OBJ_ID))
   nodex.Text = arr(OBJ_OBJ_NAME)
   Row = val(nodex.Tag)
   For i = 0 To OBJ_COL_COUNT - 1
      m_obj(Row, i) = arr(i)
   Next i
   mLock.UnlockUI
   nodex.Selected = True
   
   SEC_UpdObj = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_UpdObj")
   Err.Raise gErrhandler.LastErrNo, "SEC_UpdObj", gErrhandler.LastErrMsg
End Function

Private Function SEC_DeldObj(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
   Dim arr(0 To OBJ_COL_COUNT) As String
   Dim nodex As MSComctlLib.Node
   Dim ctrlx  As Control
   Dim i As Long, Row As Long
   
   SEC_DeldObj = False
   
   
   'Call Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("OBJ_ID", m_OBJ_ID, ErrMsg) Then Exit Function
      
   If Not SASC_CallService("SEC_DelObj", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   'Refrech data
   Set nodex = tvObjSvc.Nodes("O" & m_OBJ_ID)
   tvObjSvc.Nodes.Remove nodex.Index
   
   m_OBJ_ID = ""
   'Clear Object Info
   For Each ctrlx In txtObj
      ctrlx.Text = ""
   Next ctrlx
   'Clear Service Info
   For Each ctrlx In txtSvc
      ctrlx.Text = ""
   Next ctrlx
   
   
   
   SEC_DeldObj = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_DeldObj")
   Err.Raise gErrhandler.LastErrNo, "SEC_DeldObj", gErrhandler.LastErrMsg
End Function





Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   RestoreStatus
   Set frmDOHSEC002 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function SEC_LstObjSvc(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim i As Long, n As Long
   Dim arr() As String
   Dim nodex As MSComctlLib.Node
   Dim ctrl As Control
   
   SEC_LstObjSvc = False
   
   'Call Service SEC_LstObj
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_APP_ID, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_LstObj", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   '
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   tvObjSvc.Nodes.Clear
   m_obj.Clear
   ReDim arr(0 To OBJ_COL_COUNT - 1)
   For i = 0 To n - 1
      arr(OBJ_OBJ_ID) = g_SASC.GetValue("OBJ_ID", i)
      arr(OBJ_APP_ID) = g_SASC.GetValue("APP_ID", i)
      arr(OBJ_OBJ_CODE) = g_SASC.GetValue("OBJ_CODE", i)
      arr(OBJ_OBJ_NAME) = g_SASC.GetValue("OBJ_NAME", i)
      arr(OBJ_CREATE_USER) = g_SASC.GetValue("CREATE_USER", i)
      arr(OBJ_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", i)
      arr(OBJ_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", i)
      arr(OBJ_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", i)
      
      m_obj.Add arr
      
      Set nodex = tvObjSvc.Nodes.Add(, , "O" & arr(OBJ_OBJ_ID), arr(OBJ_OBJ_NAME))
      nodex.Tag = m_obj.ItemCount
      nodex.Bold = True
   Next i
   
   'Call Service SEC_LstService
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_ID", m_APP_ID, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_LstService", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   'Fetch data to grid buffer
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   m_svc.Clear
   ReDim arr(0 To SVC_COL_COUNT - 1)
   For i = 0 To n - 1
      arr(SVC_SVC_ID) = g_SASC.GetValue("SERVICE_ID", i)
      arr(SVC_OBJ_ID) = g_SASC.GetValue("OBJ_ID", i)
      arr(SVC_SVC_CODE) = g_SASC.GetValue("SERVICE_CODE", i)
      arr(SVC_SVC_NAME) = g_SASC.GetValue("SERVICE_NAME", i)
      arr(SVC_CREATE_USER) = g_SASC.GetValue("CREATE_USER", i)
      arr(SVC_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", i)
      arr(SVC_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", i)
      arr(SVC_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", i)
      
      m_svc.Add arr
      
      Set nodex = tvObjSvc.Nodes.Add("O" & arr(SVC_OBJ_ID), tvwChild, "S" & arr(SVC_SVC_ID), arr(SVC_SVC_NAME))
      nodex.Tag = m_svc.ItemCount
   Next i
   
   m_OBJ_ID = ""
   'Clear Object Info
   For Each ctrl In txtObj
      ctrl.Text = ""
   Next ctrl
   'Clear Service Info
   For Each ctrl In txtSvc
      ctrl.Text = ""
   Next ctrl
   
   SEC_LstObjSvc = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_LstObjSvc")
   Err.Raise gErrhandler.LastErrNo, "SEC_LstObjSvc", gErrhandler.LastErrMsg
End Function

Private Sub tvObjSvc_NodeClick(ByVal Node As MSComctlLib.Node)
   On Error GoTo ErrHandle
   
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Refresh_Info
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "tvObjSvc_NodeClick")
   MsgBox gErrhandler.LastErrMsg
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
      If Not SEC_LstObjSvc(s) Then
         ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
      End If
   Else
      tvObjSvc.Nodes.Clear
      m_obj.Clear
      m_svc.Clear
      m_APP_ID = ""
   End If
   Refresh_Info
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



