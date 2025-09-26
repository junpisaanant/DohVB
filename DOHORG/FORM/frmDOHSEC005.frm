VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmDOHSEC005 
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "ทะเบียนศูนย์เครื่องจักรกล"
   ClientHeight    =   8175
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11865
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   8175
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "จัดลำดับ"
      Enabled         =   0   'False
      Height          =   360
      Index           =   3
      Left            =   4680
      MaskColor       =   &H80000012&
      TabIndex        =   33
      Tag             =   "0"
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "หน้าหลัก"
      Height          =   360
      Index           =   6
      Left            =   9765
      MaskColor       =   &H80000012&
      TabIndex        =   36
      Top             =   7700
      WhatsThisHelpID =   1
      Width           =   1170
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "ประวัติการเปลี่ยน"
      Enabled         =   0   'False
      Height          =   360
      Index           =   5
      Left            =   7515
      MaskColor       =   &H80000012&
      TabIndex        =   35
      Tag             =   "0"
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1485
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "เปลี่ยนชื่อ/รหัส"
      Enabled         =   0   'False
      Height          =   360
      Index           =   4
      Left            =   5940
      MaskColor       =   &H80000012&
      TabIndex        =   34
      Tag             =   "0"
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1485
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "เพิ่ม"
      Enabled         =   0   'False
      Height          =   360
      Index           =   0
      Left            =   900
      MaskColor       =   &H80000012&
      TabIndex        =   30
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
      Left            =   2160
      MaskColor       =   &H80000012&
      TabIndex        =   31
      Tag             =   "0"
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdTaskbar 
      Appearance      =   0  'Flat
      Caption         =   "ลบ"
      Enabled         =   0   'False
      Height          =   360
      Index           =   2
      Left            =   3420
      MaskColor       =   &H80000012&
      TabIndex        =   32
      Tag             =   "0"
      Top             =   7700
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin MSComctlLib.TreeView tvOrg 
      Height          =   3150
      Left            =   900
      TabIndex        =   0
      Top             =   480
      Width           =   10005
      _ExtentX        =   17648
      _ExtentY        =   5556
      _Version        =   393217
      HideSelection   =   0   'False
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      Appearance      =   1
   End
   Begin SmartUI.SUITabCtrl tabPerm 
      Height          =   3915
      Left            =   900
      TabIndex        =   1
      Top             =   3720
      Width           =   10005
      _ExtentX        =   17648
      _ExtentY        =   6906
      enabled         =   "True"
      bordercolor     =   "0"
      backcolor       =   "16777215"
      captioncolor    =   "0"
      tabinactivecolor=   16438923
      Begin SmartUI.SUIFrame fraDetail 
         Height          =   3435
         Index           =   0
         Left            =   150
         TabIndex        =   37
         TabStop         =   0   'False
         Top             =   360
         Width           =   9705
         _ExtentX        =   17119
         _ExtentY        =   6059
         enabled         =   -1  'True
         borderstyle     =   1
         caption         =   "รายละเอียดศูนย์เครื่องจักรกล"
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
         bordercolor1    =   0
         bordercolor2    =   16777215
         bordercolor3    =   16777215
         backcolor       =   16777215
         backstyle       =   1
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   18
            Left            =   45
            TabIndex        =   19
            Top             =   1980
            Width           =   2505
            _ExtentX        =   4419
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
            captionwidth    =   "1900"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   0
            Left            =   7470
            TabIndex        =   38
            Top             =   3000
            Visible         =   0   'False
            Width           =   2100
            _ExtentX        =   3704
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
            caption         =   "ID "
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   20
            Left            =   45
            TabIndex        =   39
            Top             =   2655
            Width           =   3945
            _ExtentX        =   6959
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
            captionwidth    =   "1900"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   285
            Index           =   21
            Left            =   3705
            TabIndex        =   40
            Top             =   2655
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   22
            Left            =   45
            TabIndex        =   41
            Top             =   3030
            Width           =   3915
            _ExtentX        =   6906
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
            captionwidth    =   "1900"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   285
            Index           =   23
            Left            =   3705
            TabIndex        =   42
            Top             =   3000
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   4
            Left            =   45
            TabIndex        =   5
            Top             =   615
            Width           =   3450
            _ExtentX        =   6085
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
            captionwidth    =   "1900"
            caption         =   "ระดับศูนย์เครื่องจักรกล :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   1
            Left            =   45
            TabIndex        =   2
            Top             =   270
            Width           =   2400
            _ExtentX        =   4233
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "0"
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
            captionwidth    =   "1900"
            caption         =   "รหัสศูนย์เครื่องจักรกล :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   285
            Index           =   2
            Left            =   2460
            TabIndex        =   3
            Top             =   270
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "0"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   7
            Left            =   45
            TabIndex        =   8
            Top             =   960
            Width           =   2400
            _ExtentX        =   4233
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
            captionwidth    =   "1900"
            caption         =   "เลขที่ :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   15
            Left            =   7770
            TabIndex        =   16
            Top             =   1290
            Width           =   1830
            _ExtentX        =   3228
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
            caption         =   "รหัสไปรษณีย์ :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   19
            Left            =   645
            TabIndex        =   20
            Top             =   2310
            Width           =   7410
            _ExtentX        =   13070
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
            captionwidth    =   "1300"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   3
            Left            =   3060
            TabIndex        =   4
            Top             =   270
            Width           =   6540
            _ExtentX        =   11536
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
            captionwidth    =   "1800"
            caption         =   "ชื่อศูนย์เครื่องจักรกล :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   285
            Index           =   5
            Left            =   3570
            TabIndex        =   6
            Top             =   615
            Width           =   3030
            _ExtentX        =   5345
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
            caption         =   "ส่วนกลาง / ภูมิภาค :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   285
            Index           =   6
            Left            =   6165
            TabIndex        =   7
            Top             =   615
            Width           =   3435
            _ExtentX        =   6059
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
            caption         =   "ประเภทงาน :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   8
            Left            =   1200
            TabIndex        =   9
            Top             =   960
            Width           =   2100
            _ExtentX        =   3704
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
            caption         =   "หมู่ :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   9
            Left            =   3000
            TabIndex        =   10
            Top             =   960
            Width           =   2655
            _ExtentX        =   4683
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
            caption         =   "อาคาร/หมู่บ้าน : "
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   10
            Left            =   5040
            TabIndex        =   11
            Top             =   960
            Width           =   2280
            _ExtentX        =   4022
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
            caption         =   "ถนน :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   12
            Left            =   45
            TabIndex        =   13
            Top             =   1305
            Width           =   3180
            _ExtentX        =   5609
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
            captionwidth    =   "1900"
            caption         =   "อำเภอ/เขต :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   11
            Left            =   6540
            TabIndex        =   12
            Top             =   960
            Width           =   3060
            _ExtentX        =   5398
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
            captionwidth    =   "1900"
            caption         =   "ตำบล/แขวง :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   13
            Left            =   2370
            TabIndex        =   14
            Top             =   1305
            Width           =   2970
            _ExtentX        =   5239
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
            caption         =   "จังหวัด : "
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   14
            Left            =   5220
            TabIndex        =   15
            Top             =   1305
            Width           =   2505
            _ExtentX        =   4419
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
            caption         =   "ภาค : "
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   16
            Left            =   45
            TabIndex        =   17
            Top             =   1650
            Width           =   5310
            _ExtentX        =   9366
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
            captionwidth    =   "1900"
            caption         =   "เบอร์โทรศัพท์ :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   17
            Left            =   5430
            TabIndex        =   18
            Top             =   1650
            Width           =   4170
            _ExtentX        =   7355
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
            caption         =   "แฟกซ์ :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   24
            Left            =   2730
            TabIndex        =   46
            Top             =   1980
            Width           =   4065
            _ExtentX        =   7170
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
            captionwidth    =   "3300"
            caption         =   "หน่วยงานในเงินทุนฯ (ศูนย์เครื่องจักรกล) :"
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
      Begin SmartUI.SUIFrame fraDetail 
         Height          =   3435
         Index           =   1
         Left            =   150
         TabIndex        =   43
         TabStop         =   0   'False
         Top             =   360
         Width           =   9705
         _ExtentX        =   17119
         _ExtentY        =   6059
         enabled         =   -1  'True
         borderstyle     =   1
         caption         =   "รายละเอียดหัวหน้าศูนย์เครื่องจักรกล"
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
         bordercolor1    =   0
         bordercolor2    =   16777215
         bordercolor3    =   16777215
         backcolor       =   16777215
         backstyle       =   1
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   26
            Left            =   105
            TabIndex        =   22
            Top             =   735
            Width           =   9000
            _ExtentX        =   15875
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
            captionwidth    =   "3700"
            caption         =   "ตำแหน่งหัวหน้าศูนย์เครื่องจักรกล(แบบย่อ) :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   25
            Left            =   105
            TabIndex        =   21
            Top             =   360
            Width           =   9000
            _ExtentX        =   15875
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "0"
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
            captionwidth    =   "3700"
            caption         =   "ตำแหน่งหัวหน้าศูนย์เครื่องจักรกล :"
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
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   -1  'True
            appearance      =   0
         End
      End
      Begin SmartUI.SUIFrame fraDetail 
         Height          =   3435
         Index           =   2
         Left            =   150
         TabIndex        =   44
         TabStop         =   0   'False
         Top             =   360
         Width           =   9705
         _ExtentX        =   17119
         _ExtentY        =   6059
         enabled         =   -1  'True
         borderstyle     =   1
         caption         =   "รายละเอียดศูนย์เครื่องจักรกล"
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
         bordercolor1    =   0
         bordercolor2    =   16777215
         bordercolor3    =   16777215
         backcolor       =   16777215
         backstyle       =   1
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   31
            Left            =   45
            TabIndex        =   27
            Top             =   1770
            Width           =   9000
            _ExtentX        =   15875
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
            captionwidth    =   "2500"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   32
            Left            =   45
            TabIndex        =   28
            Top             =   2145
            Width           =   9000
            _ExtentX        =   15875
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
            captionwidth    =   "2500"
            caption         =   "รหัสบัญชีย่อย :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   28
            Left            =   45
            TabIndex        =   24
            Top             =   645
            Width           =   9000
            _ExtentX        =   15875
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
            captionwidth    =   "2500"
            caption         =   "เบิกจ่ายที่คลัง :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   27
            Left            =   45
            TabIndex        =   23
            Top             =   270
            Width           =   9000
            _ExtentX        =   15875
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "0"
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
            captionwidth    =   "2500"
            caption         =   "ผู้เบิกจ่ายเงิน :"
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
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   -1  'True
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   29
            Left            =   45
            TabIndex        =   25
            Top             =   1020
            Width           =   9000
            _ExtentX        =   15875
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
            captionwidth    =   "2500"
            caption         =   "รหัสเขตท้องที่ :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   30
            Left            =   45
            TabIndex        =   26
            Top             =   1395
            Width           =   9000
            _ExtentX        =   15875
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
            captionwidth    =   "2500"
            caption         =   "รหัสศูนย์ต้นทุน :"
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
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   33
            Left            =   45
            TabIndex        =   29
            Top             =   2520
            Width           =   9000
            _ExtentX        =   15875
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
            captionwidth    =   "2500"
            caption         =   "เลขประจำตัวผู้เสียภาษีอากร :"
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
      End
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "รายชื่อศูนย์เครื่องจักรกล"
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
      Left            =   900
      TabIndex        =   45
      Top             =   240
      Width           =   1860
   End
End
Attribute VB_Name = "frmDOHSEC005"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmDOHSEC005"
Private Const OBJECT_CODE = "ORGS002"

Private Const CN_ORG_ID = 0
Private Const CN_ORG_INT_TYPE = 1
Private Const CN_ORG_LEVEL = 2
Private Const CN_ORG_CODE = 3
Private Const CN_ORG_SUBCODE = 4
Private Const CN_ORG_NAME = 5

Private Const CN_ADDR_NO = 6
Private Const CN_ADDR_MOO = 7
Private Const CN_ADDR_BUILDING = 8
Private Const CN_ADDR_ROAD = 9
Private Const CN_ADDR_TUMBON = 10
Private Const CN_ADDR_AMPHUR = 11
Private Const CN_ADDR_POSTCODE = 12
Private Const CN_TEL = 13
Private Const CN_FAX = 14
Private Const CN_CHIEF_NAME = 15
Private Const CN_CHIEF_ABBR_NAME = 16

Private Const CN_PRV_ID = 17
Private Const CN_ORG_ID_PARENT = 18
Private Const CN_REMARK = 19
Private Const CN_STATUS = 20
Private Const CN_CREATE_USER = 21
Private Const CN_CREATE_DATETIME = 22
Private Const CN_UPDATE_USER = 23
Private Const CN_UPDATE_DATETIME = 24
Private Const CN_ORG_TASK = 25
Private Const CN_ORG_CENTER = 26
Private Const CN_ORG_PORTION = 27

Private Const CN_AGENT = 28
Private Const CN_FINANCE_PLACE = 29
Private Const CN_AREA_CODE = 30
Private Const CN_FUND_CODE = 31
Private Const CN_FUND_ORG_CODE = 32
Private Const CN_FUND_ACC_CODE = 33
Private Const CN_TAX_ID = 34
Private Const CN_ORG_TYPE_CODE = 35
Private Const CN_ORG_TYPE_NAME = 36

Private Const CN_ORG_FUND_FLAG = 37

Private Const CN_COL_COUNT = 38


Private m_ArrOrg As CgrdArray
Private mLock As clsLockUI
Private m_sCurNode As String
Private m_isExpanded As Boolean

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
            
         Case "SET-ORDER"
            cmdTaskbar(3).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdTaskbar(3).Enabled = cmdTaskbar(3).Tag
            
         Case "CHANGE" 'เปลี่ยนชื่อ
            cmdTaskbar(4).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdTaskbar(4).Enabled = cmdTaskbar(4).Tag
            
         Case "DESC" 'แสดงรายละเอียด
            cmdTaskbar(5).Tag = val(g_SASC.GetValue("STATUS", i))
            cmdTaskbar(5).Enabled = cmdTaskbar(5).Tag
         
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



Private Function List_Org(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
Dim cnode As Node
Dim xnode As Node
Dim n As Long, i As Long
Dim arr(0 To CN_COL_COUNT - 1) As String

   List_Org = False
      
   
   'Input Param
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
      
   'Call service
   If Not SASC_CallService("ORG_LstOrg", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   'Mark Delete
   For Each cnode In tvOrg.Nodes
      cnode.Tag = -1
   Next cnode
   
   m_ArrOrg.Clear
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      arr(CN_ORG_ID) = g_SASC.GetValue("ORG_ID", i)
      arr(CN_ORG_INT_TYPE) = g_SASC.GetValue("ORG_INT_TYPE", i)
      arr(CN_ORG_LEVEL) = g_SASC.GetValue("ORG_LEVEL", i)
      arr(CN_ORG_CODE) = g_SASC.GetValue("ORG_CODE", i)
      arr(CN_ORG_SUBCODE) = g_SASC.GetValue("ORG_SUBCODE", i)
      arr(CN_ORG_NAME) = g_SASC.GetValue("ORG_NAME", i)
      
      arr(CN_ADDR_NO) = g_SASC.GetValue("ADDR_NO", i)
      arr(CN_ADDR_MOO) = g_SASC.GetValue("ADDR_MOO", i)
      arr(CN_ADDR_BUILDING) = g_SASC.GetValue("ADDR_BUILDING", i)
      arr(CN_ADDR_ROAD) = g_SASC.GetValue("ADDR_ROAD", i)
      arr(CN_ADDR_TUMBON) = g_SASC.GetValue("ADDR_TUMBON", i)
      arr(CN_ADDR_AMPHUR) = g_SASC.GetValue("ADDR_AMPHUR", i)
      arr(CN_ADDR_POSTCODE) = g_SASC.GetValue("ADDR_POSTCODE", i)
      arr(CN_TEL) = g_SASC.GetValue("TEL", i)
      arr(CN_FAX) = g_SASC.GetValue("FAX", i)
      arr(CN_CHIEF_NAME) = g_SASC.GetValue("CHIEF_NAME", i)
      arr(CN_CHIEF_ABBR_NAME) = g_SASC.GetValue("CHIEF_ABBR_NAME", i)
      
      arr(CN_PRV_ID) = g_SASC.GetValue("PRV_ID", i)
      arr(CN_ORG_ID_PARENT) = g_SASC.GetValue("ORG_ID_PARENT", i)
      arr(CN_REMARK) = g_SASC.GetValue("REMARK", i)
      arr(CN_STATUS) = g_SASC.GetValue("STATUS", i)
      arr(CN_CREATE_USER) = g_SASC.GetValue("CREATE_USER", i)
      arr(CN_CREATE_DATETIME) = g_SASC.GetValue("CREATE_DATETIME", i)
      arr(CN_UPDATE_USER) = g_SASC.GetValue("UPDATE_USER", i)
      arr(CN_UPDATE_DATETIME) = g_SASC.GetValue("UPDATE_DATETIME", i)
      arr(CN_ORG_TASK) = g_SASC.GetValue("ORG_TASK", i)
      arr(CN_ORG_CENTER) = g_SASC.GetValue("ORG_CENTER", i)
      arr(CN_ORG_PORTION) = g_SASC.GetValue("ORG_PORTION", i)
      
      arr(CN_AGENT) = g_SASC.GetValue("AGENT", i)
      arr(CN_FINANCE_PLACE) = g_SASC.GetValue("FINANCE_PLACE", i)
      arr(CN_AREA_CODE) = g_SASC.GetValue("AREA_CODE", i)
      arr(CN_FUND_CODE) = g_SASC.GetValue("FUND_CODE", i)
      arr(CN_FUND_ORG_CODE) = g_SASC.GetValue("FUND_ORG_CODE", i)
      arr(CN_FUND_ACC_CODE) = g_SASC.GetValue("FUND_ACC_CODE", i)
      arr(CN_TAX_ID) = g_SASC.GetValue("TAX_ID", i)
      
      arr(CN_ORG_TYPE_CODE) = g_SASC.GetValue("ORG_TYPE_CODE", i)
      arr(CN_ORG_TYPE_NAME) = g_SASC.GetValue("ORG_TYPE_NAME", i)
      arr(CN_ORG_FUND_FLAG) = g_SASC.GetValue("ORG_FUND_FLAG", i)
      m_ArrOrg.Add arr
      
      On Error Resume Next
      Set cnode = Nothing
      Set cnode = tvOrg.Nodes("ID" & arr(CN_ORG_ID))
      If Err.Number > 0 Then
         If arr(CN_ORG_ID_PARENT) = "" Then
            Set cnode = tvOrg.Nodes.Add(, , "ID" & arr(CN_ORG_ID), arr(CN_ORG_NAME))
         Else
            Set cnode = tvOrg.Nodes.Add("ID" & arr(CN_ORG_ID_PARENT), tvwChild, "ID" & arr(CN_ORG_ID), arr(CN_ORG_NAME))
         End If
      Else
         cnode.Text = arr(CN_ORG_NAME)
         If Len(arr(CN_ORG_ID_PARENT)) > 0 Then
            If m_ArrOrg(cnode.Parent.Tag, CN_ORG_ID) <> arr(CN_ORG_ID_PARENT) Then
               tvOrg.Nodes.Remove (cnode.Index)
               Set cnode = tvOrg.Nodes.Add("ID" & arr(CN_ORG_ID_PARENT), tvwChild, "ID" & arr(CN_ORG_ID), arr(CN_ORG_NAME))
            End If
         End If
      End If
      cnode.Tag = i + 1
      
      'If m_sCurNode = arr(CN_ORG_CODE) & arr(CN_ORG_SUBCODE) Then
      If m_sCurNode = arr(CN_ORG_ID) Then
         Set xnode = cnode
      End If
   Next i
   
   'Delete Mark Delete
   For Each cnode In tvOrg.Nodes
      If cnode.Tag = -1 Then
         tvOrg.Nodes.Remove (cnode.Index)
      End If
   Next cnode
   
   If Not (xnode Is Nothing) Then
      xnode.EnsureVisible
      xnode.Selected = True
      xnode.Expanded = m_isExpanded
   End If
   If Not (tvOrg.SelectedItem Is Nothing) Then
      Refresh_Info val(tvOrg.SelectedItem.Tag)
   End If
   g_LkOrg.RefreshData
   List_Org = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "List_Org")
   Err.Raise gErrhandler.LastErrNo, "List_Org", gErrhandler.LastErrMsg
End Function


Private Sub Org_Add()
On Error GoTo ErrHandle
   Dim ErrMsg  As String
   Dim frm As frmDOHSEC005_2
   Dim Row As Long
   Dim OrgIntType As String, OrgTask As String, OrgCenter As String
   Dim OrgLevel As String, OrgCode As String, OrgSubCode As String
   Dim OrgName As String, PrvID As String
   Dim OrgPortion As String, OrgIDParent As String, Remark As String, Status As String
   
   Dim ADDR_NO As String
   Dim ADDR_MOO As String
   Dim ADDR_BUILDING As String
   Dim ADDR_ROAD As String
   Dim ADDR_TUMBON As String
   Dim ADDR_AMPHUR As String
   Dim ADDR_POSTCODE As String
   Dim TEL As String
   Dim FAX As String
   Dim CHIEF_NAME As String
   Dim CHIEF_ABBR_NAME As String
   
   Dim AGENT As String
   Dim FINANCE_PLACE As String
   Dim AREA_CODE As String
   Dim FUND_CODE As String
   Dim FUND_ORG_CODE As String
   Dim FUND_ACC_CODE As String
   Dim TAX_ID As String
   Dim ORG_TYPE_CODE As String
   Dim ORG_FUND_FLAG As String
   
   Dim bRet As Boolean
   'Pre Condition
   If tvOrg.SelectedItem Is Nothing Then
      ErrMsg = MSG_ORG_ERR_0009
      GoTo DISPLAY_ERR
   End If
   Row = val(tvOrg.SelectedItem.Tag)
   m_isExpanded = tvOrg.SelectedItem.Expanded
   
   If m_ArrOrg(Row, CN_ORG_LEVEL) = CODE_LAST_ORG_LEVEL Then
      ErrMsg = Format_MSG(MSG_ORG_ERR_0010, g_LkOrgLevel(m_ArrOrg(Row, CN_ORG_LEVEL), "ORG_LEVEL_NAME"))
      GoTo DISPLAY_ERR
   End If
   If m_ArrOrg(Row, CN_ORG_INT_TYPE) = "E" And m_ArrOrg(Row, CN_ORG_ID_PARENT) <> "" Then
      ErrMsg = MSG_ORG_ERR_0011
      GoTo DISPLAY_ERR
   End If
   
   'Keyin
   Set frm = New frmDOHSEC005_2
   frm.Mode = ifAddNew
   frm.OrgLevel = Get_OrgLowerLevel(m_ArrOrg(Row, CN_ORG_LEVEL))
   frm.OrgIDParent = m_ArrOrg(Row, CN_ORG_ID)
   frm.OrgIntType = m_ArrOrg(Row, CN_ORG_INT_TYPE)
   
   Do
      frm.Show vbModal
      
      If frm.RetVal = ev_RET_CANCEL Then
         Unload frm
         Exit Sub
      End If
      OrgIntType = m_ArrOrg(Row, CN_ORG_INT_TYPE)
      OrgTask = g_LkOrgTask.ValueEx(frm.cboTask.ListIndex, "ORG_TASK_CODE")
      OrgCenter = frm.OrgCenter 'g_LkOrgCenter.ValueEx(frm.cboCenter.ListIndex, "CODE")
      OrgLevel = frm.OrgLevel
      OrgCode = frm.OrgCode 'frm.txtOrg(0).Text
      OrgSubCode = frm.OrgSubCode 'frm.txtOrg(1).Text
      OrgName = frm.OrgName 'frm.txtOrg(2).Text
      
      ADDR_NO = frm.ADDR_NO
      ADDR_MOO = frm.ADDR_MOO
      ADDR_BUILDING = frm.ADDR_BUILDING
      ADDR_ROAD = frm.ADDR_ROAD
      ADDR_TUMBON = frm.ADDR_TUMBON
      ADDR_AMPHUR = frm.ADDR_AMPHUR
      ADDR_POSTCODE = frm.ADDR_POSTCODE
      TEL = frm.TEL
      FAX = frm.CHIEF_NAME
      CHIEF_NAME = frm.CHIEF_NAME
      CHIEF_ABBR_NAME = frm.CHIEF_ABBR_NAME
      
      AGENT = frm.AGENT
      FINANCE_PLACE = frm.FINANCE_PLACE
      AREA_CODE = frm.AREA_CODE
      FUND_CODE = frm.FUND_CODE
      FUND_ORG_CODE = frm.FUND_ORG_CODE
      FUND_ACC_CODE = frm.FUND_ACC_CODE
      TAX_ID = frm.TAX_ID
      ORG_TYPE_CODE = frm.OrgTypeCode
      PrvID = frm.PrvID  'g_LkProvince.ValueEx(frm.cboProvice.ListIndex, "PRV_ID")
      OrgPortion = frm.OrgPortion 'g_LkRegion.ValueEx(frm.cboRegion.ListIndex, "REGION_CODE")
      OrgIDParent = m_ArrOrg(Row, CN_ORG_ID)
      Remark = frm.Remark
      Status = frm.Status  'g_lkStatus.ValueEx(frm.cboStatus.ListIndex, "CODE")
      ORG_FUND_FLAG = frm.ORG_FUND_FLAG
         
      'Add service input
      If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_INT_TYPE", OrgIntType, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_TASK", OrgTask, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_CENTER", OrgCenter, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_LEVEL", OrgLevel, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_CODE", OrgCode, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_SUBCODE", OrgSubCode, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_NAME", OrgName, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      
      If Not SASC_AddValue("ADDR_NO", ADDR_NO, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ADDR_MOO", ADDR_MOO, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ADDR_BUILDING", ADDR_BUILDING, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ADDR_ROAD", ADDR_ROAD, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ADDR_TUMBON", ADDR_TUMBON, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ADDR_AMPHUR", ADDR_AMPHUR, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ADDR_POSTCODE", ADDR_POSTCODE, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("TEL", TEL, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("FAX", FAX, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("REMARK", Remark, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("CHIEF_NAME", CHIEF_NAME, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("CHIEF_ABBR_NAME", CHIEF_ABBR_NAME, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("AGENT", AGENT, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("FINANCE_PLACE", FINANCE_PLACE, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("AREA_CODE", AREA_CODE, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("FUND_CODE", FUND_CODE, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("FUND_ORG_CODE", FUND_ORG_CODE, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("FUND_ACC_CODE", FUND_ACC_CODE, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("TAX_ID", TAX_ID, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      
      If Not SASC_AddValue("PRV_ID", PrvID, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_PORTION", OrgPortion, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_ID_PARENT", OrgIDParent, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("REMARK", Remark, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("STATUS", Status, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_TYPE_CODE", ORG_TYPE_CODE, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_FUND_FLAG", ORG_FUND_FLAG, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
   
      'Call service
      bRet = SASC_CallService("ORG_InsOrg", ErrMsg, g_lTOTrans)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
      bRet = SASC_RetOK(ErrMsg)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
      
DISPLAY_LOOP_ERR:
      If Not bRet Then
         ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      End If
   Loop Until bRet
   Unload frm
   
   m_sCurNode = g_SASC.GetValue("ORG_ID")
   
   Call List_Org(ErrMsg)
      
BEFORE_EXIT:
   Exit Sub
   
DISPLAY_ERR:
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   Exit Sub
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Org_Add")
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   Err.Raise gErrhandler.LastErrNo, "Org_Add", gErrhandler.LastErrMsg
End Sub

Private Sub Org_ChangeCode()
On Error GoTo ErrHandle
   Dim ErrMsg As String
   Dim bRet As Boolean
   Dim frm As frmChangeOrgName
   Dim Row As Long
   Dim OrgCode As String, OrgSubCode As String, OrgName As String
   Dim Remark As String, StartDate As String
   
   'Pre Condition
   If tvOrg.SelectedItem Is Nothing Then
      ErrMsg = MSG_ORG_ERR_0012
      GoTo DISPLAY_ERR
   End If
   
   Row = val(tvOrg.SelectedItem.Tag)
   m_isExpanded = tvOrg.SelectedItem.Expanded
   
   If tvOrg.SelectedItem.Parent Is Nothing Then
      ErrMsg = MSG_ORG_ERR_0013
      GoTo DISPLAY_ERR
   End If
   
   Set frm = New frmChangeOrgName
   frm.OrgID = m_ArrOrg(Row, CN_ORG_ID)
   frm.OrgCode = m_ArrOrg(Row, CN_ORG_CODE)
   frm.OrgSubCode = m_ArrOrg(Row, CN_ORG_SUBCODE)
   frm.OrgName = m_ArrOrg(Row, CN_ORG_NAME)
   frm.Remark = m_ArrOrg(Row, CN_REMARK)
   Do
      frm.Show vbModal
      
      If frm.RetVal = ev_RET_CANCEL Then
         Unload frm
         Exit Sub
      End If
         
      OrgCode = frm.OrgCode
      OrgSubCode = frm.OrgSubCode
      OrgName = frm.OrgName
      Remark = frm.Remark
      StartDate = frm.StartDate
            
      'Add service input
      If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_ID", m_ArrOrg(Row, CN_ORG_ID), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_ID_PARENT", m_ArrOrg(Row, CN_ORG_ID_PARENT), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_CODE", OrgCode, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_SUBCODE", OrgSubCode, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_NAME", OrgName, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("REMARK", Remark, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("START_DATE", StartDate, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      
      'Call service
      bRet = SASC_CallService("ORG_ChangeOrg", ErrMsg, g_lTOTrans)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
      bRet = SASC_RetOK(ErrMsg)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
      
DISPLAY_LOOP_ERR:
      If Not bRet Then
         ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      End If
   Loop Until bRet
   Unload frm
   
   m_sCurNode = m_ArrOrg(Row, CN_ORG_ID)
   Call List_Org(ErrMsg)
      
BEFORE_EXIT:
   Exit Sub
   
DISPLAY_ERR:
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   Exit Sub
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Org_ChangeCode")
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   Err.Raise gErrhandler.LastErrNo, "Org_ChangeCode", gErrhandler.LastErrMsg
End Sub

Private Sub Org_Edit()
On Error GoTo ErrHandle
   Dim ErrMsg As String
   Dim bRet As Boolean
   Dim frm As frmDOHSEC005_2
   Dim Row As Long
   Dim OrgIntType As String, OrgTask As String, OrgCenter As String
   Dim OrgLevel As String, OrgCode As String, OrgSubCode As String
   Dim OrgName As String, Addr1 As String, Addr2 As String, PrvID As String
   Dim OrgPortion As String, OrgIDParent As String, Remark As String, Status As String
   Dim ADDR_NO As String
   Dim ADDR_MOO As String
   Dim ADDR_BUILDING As String
   Dim ADDR_ROAD As String
   Dim ADDR_TUMBON As String
   Dim ADDR_AMPHUR As String
   Dim ADDR_POSTCODE As String
   Dim TEL As String
   Dim FAX As String
   Dim ORG_TYPE_CODE As String
   Dim CHIEF_NAME As String
   Dim CHIEF_ABBR_NAME As String
   
   Dim AGENT As String
   Dim FINANCE_PLACE As String
   Dim AREA_CODE As String
   Dim FUND_CODE As String
   Dim FUND_ORG_CODE As String
   Dim FUND_ACC_CODE As String
   Dim TAX_ID As String
   Dim ORG_FUND_FLAG As String

   
   'Pre Condition
   If tvOrg.SelectedItem Is Nothing Then
      ErrMsg = MSG_ORG_ERR_0012
      GoTo DISPLAY_ERR
   End If
   Row = val(tvOrg.SelectedItem.Tag)
   m_isExpanded = tvOrg.SelectedItem.Expanded
   If tvOrg.SelectedItem.Parent Is Nothing Then
      ErrMsg = MSG_ORG_ERR_0013
      GoTo DISPLAY_ERR
   End If
   
   Set frm = New frmDOHSEC005_2
   frm.Mode = ifEdit
   frm.OrgIntType = m_ArrOrg(Row, CN_ORG_INT_TYPE)
   frm.OrgLevel = m_ArrOrg(Row, CN_ORG_LEVEL)
   frm.OrgTask = m_ArrOrg(Row, CN_ORG_TASK)
   frm.OrgCenter = m_ArrOrg(Row, CN_ORG_CENTER)
   frm.OrgLevel = m_ArrOrg(Row, CN_ORG_LEVEL)
   frm.OrgCode = m_ArrOrg(Row, CN_ORG_CODE)
   frm.OrgSubCode = m_ArrOrg(Row, CN_ORG_SUBCODE)
   frm.OrgName = m_ArrOrg(Row, CN_ORG_NAME)
   
   frm.ADDR_NO = m_ArrOrg(Row, CN_ADDR_NO)
   frm.ADDR_MOO = m_ArrOrg(Row, CN_ADDR_MOO)
   frm.ADDR_BUILDING = m_ArrOrg(Row, CN_ADDR_BUILDING)
   frm.ADDR_ROAD = m_ArrOrg(Row, CN_ADDR_ROAD)
   frm.ADDR_TUMBON = m_ArrOrg(Row, CN_ADDR_TUMBON)
   frm.ADDR_AMPHUR = m_ArrOrg(Row, CN_ADDR_AMPHUR)
   frm.ADDR_POSTCODE = m_ArrOrg(Row, CN_ADDR_POSTCODE)
   frm.TEL = m_ArrOrg(Row, CN_TEL)
   frm.FAX = m_ArrOrg(Row, CN_FAX)
   frm.Remark = m_ArrOrg(Row, CN_REMARK)
   
   frm.CHIEF_NAME = m_ArrOrg(Row, CN_CHIEF_NAME)
   frm.CHIEF_ABBR_NAME = m_ArrOrg(Row, CN_CHIEF_ABBR_NAME)
      
   frm.AGENT = m_ArrOrg(Row, CN_AGENT)
   frm.FINANCE_PLACE = m_ArrOrg(Row, CN_FINANCE_PLACE)
   frm.AREA_CODE = m_ArrOrg(Row, CN_AREA_CODE)
   frm.FUND_CODE = m_ArrOrg(Row, CN_FUND_CODE)
   frm.FUND_ORG_CODE = m_ArrOrg(Row, CN_FUND_ORG_CODE)
   frm.FUND_ACC_CODE = m_ArrOrg(Row, CN_FUND_ACC_CODE)
   frm.TAX_ID = m_ArrOrg(Row, CN_TAX_ID)
   frm.OrgTypeCode = m_ArrOrg(Row, CN_ORG_TYPE_CODE)

   frm.PrvID = m_ArrOrg(Row, CN_PRV_ID)
   frm.OrgPortion = m_ArrOrg(Row, CN_ORG_PORTION)
   frm.OrgIDParent = m_ArrOrg(Row, CN_ORG_ID_PARENT)
   frm.Remark = m_ArrOrg(Row, CN_REMARK)
   frm.Status = m_ArrOrg(Row, CN_STATUS)
   frm.ORG_FUND_FLAG = m_ArrOrg(Row, CN_ORG_FUND_FLAG)
   
   Do
      frm.Show vbModal
      
      If frm.RetVal = ev_RET_CANCEL Then
         Unload frm
         Exit Sub
      End If
      
'      OrgIntType = m_ArrOrg(row, CN_ORG_INT_TYPE)
'      OrgTask = g_LkOrgTask.ValueEx(frm.cboTask.ItemData(frm.cboTask.ListIndex), "CODE")
'      OrgCenter = g_LkOrgCenter.ValueEx(frm.cboCenter.ItemData(frm.cboCenter.ListIndex), "CODE")
'      OrgLevel = frm.OrgLevel
'      OrgCode = frm.txtOrg(0).Text
'      OrgSubCode = frm.txtOrg(1).Text
'      OrgName = frm.txtOrg(2).Text
'      Addr1 = frm.txtOrg(4).Text
'      Addr2 = frm.txtOrg(5).Text
'      PrvID = g_LkProvince.ValueEx(frm.cboProvice.ItemData(frm.cboProvice.ListIndex), "PRV_ID")
'      OrgPortion = g_LkRegion.ValueEx(frm.cboRegion.ItemData(frm.cboRegion.ListIndex), "REGION_CODE")
'      OrgIDParent = frm.OrgIDParent
'      Remark = frm.txtOrg(6).Text
'      Status = g_lkStatus.ValueEx(frm.cboStatus.ItemData(frm.cboStatus.ListIndex), "CODE")
         
      OrgIntType = m_ArrOrg(Row, CN_ORG_INT_TYPE)
      OrgTask = frm.OrgTask 'g_LkOrgTask.ValueEx(frm.cboTask.ListIndex, "CODE")
      OrgCenter = frm.OrgCenter 'g_LkOrgCenter.ValueEx(frm.cboCenter.ListIndex, "CODE")
      OrgLevel = frm.OrgLevel
      OrgCode = frm.OrgCode 'frm.txtOrg(0).Text
      OrgSubCode = frm.OrgSubCode 'frm.txtOrg(1).Text
      OrgName = frm.OrgName 'frm.txtOrg(2).Text
      
      ADDR_NO = frm.ADDR_NO 'txtOrg(4).Text
      ADDR_MOO = frm.ADDR_MOO 'txtOrg(5).Text
      ADDR_BUILDING = frm.ADDR_BUILDING 'txtOrg(6).Text
      ADDR_ROAD = frm.ADDR_ROAD 'txtOrg(7).Text
      ADDR_TUMBON = frm.ADDR_TUMBON 'txtOrg(8).Text
      ADDR_AMPHUR = frm.ADDR_AMPHUR 'txtOrg(9).Text
      ADDR_POSTCODE = frm.ADDR_POSTCODE 'txtOrg(10).Text
      TEL = frm.TEL 'txtOrg(11).Text
      FAX = frm.FAX 'txtOrg(12).Text
      Remark = frm.Remark 'txtOrg(13).Text
   
      CHIEF_NAME = frm.CHIEF_NAME 'txtOrg(14).Text
      CHIEF_ABBR_NAME = frm.CHIEF_ABBR_NAME 'txtOrg(15).Text
      
      AGENT = frm.AGENT 'txtOrg(16).Text
      FINANCE_PLACE = frm.FINANCE_PLACE 'txtOrg(17).Text
      AREA_CODE = frm.AREA_CODE 'txtOrg(18).Text
      FUND_CODE = frm.FUND_CODE 'txtOrg(19).Text
      FUND_ORG_CODE = frm.FUND_ORG_CODE 'txtOrg(20).Text
      FUND_ACC_CODE = frm.FUND_ACC_CODE 'txtOrg(21).Text
      TAX_ID = frm.TAX_ID 'txtOrg(22).Text

      PrvID = frm.PrvID  'g_LkProvince.ValueEx(frm.cboProvice.ListIndex, "PRV_ID")
      OrgPortion = frm.OrgPortion 'g_LkRegion.ValueEx(frm.cboRegion.ListIndex, "REGION_CODE")
      OrgIDParent = frm.OrgIDParent
      Status = frm.Status  'g_lkStatus.ValueEx(frm.cboStatus.ListIndex, "CODE")
      ORG_TYPE_CODE = frm.OrgTypeCode
      ORG_FUND_FLAG = frm.ORG_FUND_FLAG
      
      'Add service input
      If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_ID", m_ArrOrg(Row, CN_ORG_ID), ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_INT_TYPE", OrgIntType, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_TASK", OrgTask, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_CENTER", OrgCenter, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_LEVEL", OrgLevel, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_CODE", OrgCode, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_SUBCODE", OrgSubCode, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_NAME", OrgName, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      
      If Not SASC_AddValue("ADDR_NO", ADDR_NO, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ADDR_MOO", ADDR_MOO, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ADDR_BUILDING", ADDR_BUILDING, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ADDR_ROAD", ADDR_ROAD, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ADDR_TUMBON", ADDR_TUMBON, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ADDR_AMPHUR", ADDR_AMPHUR, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ADDR_POSTCODE", ADDR_POSTCODE, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("TEL", TEL, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("FAX", FAX, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("REMARK", Remark, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("CHIEF_NAME", CHIEF_NAME, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("CHIEF_ABBR_NAME", CHIEF_ABBR_NAME, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("AGENT", AGENT, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("FINANCE_PLACE", FINANCE_PLACE, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("AREA_CODE", AREA_CODE, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("FUND_CODE", FUND_CODE, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("FUND_ORG_CODE", FUND_ORG_CODE, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("FUND_ACC_CODE", FUND_ACC_CODE, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("TAX_ID", TAX_ID, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      
      If Not SASC_AddValue("PRV_ID", PrvID, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_PORTION", OrgPortion, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_ID_PARENT", OrgIDParent, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("REMARK", Remark, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("STATUS", Status, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_TYPE_CODE", ORG_TYPE_CODE, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      If Not SASC_AddValue("ORG_FUND_FLAG", ORG_FUND_FLAG, ErrMsg) Then GoTo DISPLAY_LOOP_ERR
      
      'Call service
      bRet = SASC_CallService("ORG_UpdOrg", ErrMsg, g_lTOTrans)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
      bRet = SASC_RetOK(ErrMsg)
      If Not bRet Then GoTo DISPLAY_LOOP_ERR
      
DISPLAY_LOOP_ERR:
      If Not bRet Then
         ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
      End If
   Loop Until bRet
   Unload frm
   ShowMsg MSG_ORG_ERR_0060, vbInformation
   
   m_sCurNode = m_ArrOrg(Row, CN_ORG_ID)
   Call List_Org(ErrMsg)
   

BEFORE_EXIT:
   Exit Sub
   
DISPLAY_ERR:
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   ShowMsg ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   Exit Sub
   
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Org_Edit")
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   Err.Raise gErrhandler.LastErrNo, "Org_Edit", gErrhandler.LastErrMsg
End Sub


Private Function Org_Order(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim frm As frmOrderOrg
   Dim Row As Long, i As Long, n As Long
   Dim Data() As String
   Dim nodex As MSComctlLib.Node
   
   Org_Order = False
   'Pre Condition
   If tvOrg.SelectedItem Is Nothing Then
      ErrMsg = MSG_ORG_ERR_0014
      Exit Function
   End If
   Row = val(tvOrg.SelectedItem.Tag)
   m_isExpanded = tvOrg.SelectedItem.Expanded
   If tvOrg.SelectedItem.Children = 0 Then
      ErrMsg = MSG_ORG_ERR_0015
      Exit Function
   End If
   
   Set frm = New frmOrderOrg
   
   frm.OrgIDParent = m_ArrOrg(Row, CN_ORG_ID)
   frm.Show vbModal
   If (frm.RetVal = ev_RET_CANCEL) Or (frm.OrgCount = 0) Then
      Org_Order = True
      Exit Function
   End If
   n = frm.OrgCount
   ReDim Data(0 To n - 1)
   For i = 0 To frm.OrgCount - 1
      Data(i) = frm.OrgID(i)
   Next i
   Unload frm
   
   'Add service input
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("RECORD_COUNT", CStr(n), ErrMsg) Then Exit Function
   For i = 0 To n - 1
      If Not SASC_AddValue("ORG_ID", Data(i), ErrMsg, i) Then Exit Function
   Next i
   
   'Call service
   If Not SASC_CallService("ORG_OrderOrg", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   'm_sCurNode = m_ArrOrg(Row, CN_ORG_CODE) & m_ArrOrg(Row, CN_ORG_SUBCODE)
   m_sCurNode = m_ArrOrg(Row, CN_ORG_ID)
   Set nodex = tvOrg.SelectedItem.Child
   While Not (nodex Is Nothing)
      tvOrg.Nodes.Remove nodex.Index
      Set nodex = tvOrg.SelectedItem.Child
   Wend
   Call List_Org(ErrMsg)
      
   Org_Order = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Org_Order")
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   Err.Raise gErrhandler.LastErrNo, "Org_Order", gErrhandler.LastErrMsg
End Function



Private Function Org_Delete(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim Row As Long
   Dim cnode As Node
   Org_Delete = False
   'Pre Condition
   If tvOrg.SelectedItem Is Nothing Then
      ErrMsg = MSG_ORG_ERR_0016
      Exit Function
   End If
   
   If tvOrg.SelectedItem.Parent Is Nothing Then
      ErrMsg = MSG_ORG_ERR_0017
      Exit Function
   End If
   
   If Not (tvOrg.SelectedItem.Child Is Nothing) Then
      ErrMsg = MSG_ORG_ERR_0018
      Exit Function
   End If
      
   If ShowMsg(Format_MSG(MSG_ORG_ERR_0019, tvOrg.SelectedItem.Text), vbOKCancel + vbQuestion) = vbCancel Then
      Org_Delete = True
      Exit Function
   End If
   
   Row = val(tvOrg.SelectedItem.Tag)
   'Add service input
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("ORG_ID", m_ArrOrg(Row, CN_ORG_ID), ErrMsg) Then Exit Function
   
   'Call service
   
   If Not SASC_CallService("ORG_DelOrg", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   If tvOrg.SelectedItem.Parent.Children = 1 Then
      Row = val(tvOrg.SelectedItem.Parent.Tag)
   Else
      If tvOrg.SelectedItem.LastSibling.Index = tvOrg.SelectedItem.Index Then
         Row = val(tvOrg.SelectedItem.Previous.Tag)
      Else
         Row = val(tvOrg.SelectedItem.Next.Tag)
      End If
   End If
   'm_sCurNode = m_ArrOrg(Row, CN_ORG_CODE) & m_ArrOrg(Row, CN_ORG_SUBCODE)
   m_sCurNode = m_ArrOrg(Row, CN_ORG_ID)
   m_isExpanded = False
   Call List_Org(ErrMsg)
      
   Org_Delete = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Org_Delete")
   Err.Raise gErrhandler.LastErrNo, "Org_Delete", gErrhandler.LastErrMsg
End Function



Private Function Org_ShowHistory(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim frm As frmOrgHis
   Dim Row As Long
   
   Org_ShowHistory = False
   'Pre Condition
   If tvOrg.SelectedItem Is Nothing Then
      ErrMsg = MSG_ORG_ERR_0020
      Exit Function
   End If
   Row = val(tvOrg.SelectedItem.Tag)
   
   Set frm = New frmOrgHis
   frm.OrgID = m_ArrOrg(Row, CN_ORG_ID)
   frm.OrgName = m_ArrOrg(Row, CN_ORG_NAME)
   frm.Show vbModal
   
   Org_ShowHistory = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Org_ShowHistory")
   If Not (frm Is Nothing) Then
      Unload frm
   End If
   Err.Raise gErrhandler.LastErrNo, "Org_ShowHistory", gErrhandler.LastErrMsg
End Function

Private Sub Refresh_Info(ByVal Row As Long)
On Error GoTo ErrHandle
Dim temp As String
   txtOrg(0).Text = m_ArrOrg(Row, CN_ORG_ID)
   txtOrg(1).Text = m_ArrOrg(Row, CN_ORG_CODE)
   txtOrg(2).Text = m_ArrOrg(Row, CN_ORG_SUBCODE)
   txtOrg(3).Text = m_ArrOrg(Row, CN_ORG_NAME)
   txtOrg(4).Text = g_LkOrgLevel(m_ArrOrg(Row, CN_ORG_LEVEL), "ORG_LEVEL_NAME")
   txtOrg(5).Text = IIf(m_ArrOrg(Row, CN_ORG_CENTER) = CODE_ORG_CENTER_Y, MSG_ORG_CENTER_Y, MSG_ORG_CENTER_N)

   txtOrg(6).Text = m_ArrOrg(Row, CN_ORG_TASK) 'g_LkOrgTask(m_ArrOrg(Row, CN_ORG_TASK), "DESC")
   
   txtOrg(7).Text = m_ArrOrg(Row, CN_ADDR_NO)
   txtOrg(8).Text = m_ArrOrg(Row, CN_ADDR_MOO)
   txtOrg(9).Text = m_ArrOrg(Row, CN_ADDR_BUILDING)
   txtOrg(10).Text = m_ArrOrg(Row, CN_ADDR_ROAD)
   txtOrg(11).Text = m_ArrOrg(Row, CN_ADDR_TUMBON)
   txtOrg(12).Text = m_ArrOrg(Row, CN_ADDR_AMPHUR)
   txtOrg(13).Text = g_LkProvince(m_ArrOrg(Row, CN_PRV_ID), "PRV_NAME")
   txtOrg(14).Text = g_LkRegion(m_ArrOrg(Row, CN_ORG_PORTION), "REGION_NAME")
   txtOrg(15).Text = m_ArrOrg(Row, CN_ADDR_POSTCODE)
   txtOrg(16).Text = m_ArrOrg(Row, CN_TEL)
   txtOrg(17).Text = m_ArrOrg(Row, CN_FAX)
   
   txtOrg(18).Text = Get_Status(m_ArrOrg(Row, CN_STATUS))
   txtOrg(19).Text = m_ArrOrg(Row, CN_REMARK)
   txtOrg(20).Text = m_ArrOrg(Row, CN_CREATE_USER)
   txtOrg(21).Text = DateYMD2DMY(m_ArrOrg(Row, CN_CREATE_DATETIME), True)
   txtOrg(22).Text = m_ArrOrg(Row, CN_UPDATE_USER)
   txtOrg(23).Text = DateYMD2DMY(m_ArrOrg(Row, CN_UPDATE_DATETIME), True)
   
   txtOrg(25).Text = m_ArrOrg(Row, CN_CHIEF_NAME)
   txtOrg(26).Text = m_ArrOrg(Row, CN_CHIEF_ABBR_NAME)
   
   txtOrg(27).Text = m_ArrOrg(Row, CN_AGENT)
   txtOrg(28).Text = m_ArrOrg(Row, CN_FINANCE_PLACE)
   txtOrg(29).Text = m_ArrOrg(Row, CN_AREA_CODE)
   txtOrg(30).Text = m_ArrOrg(Row, CN_FUND_CODE)
   txtOrg(31).Text = m_ArrOrg(Row, CN_FUND_ORG_CODE)
   txtOrg(32).Text = m_ArrOrg(Row, CN_FUND_ACC_CODE)
   txtOrg(33).Text = m_ArrOrg(Row, CN_TAX_ID)
   
   If m_ArrOrg(Row, CN_ORG_FUND_FLAG) = "Y" Then
      txtOrg(24).Text = "ใช่"
   ElseIf m_ArrOrg(Row, CN_ORG_FUND_FLAG) = "N" Then
      txtOrg(24).Text = "ไม่ใช่"
   End If
   
   'm_sCurNode = m_ArrOrg(Row, CN_ORG_CODE) & m_ArrOrg(Row, CN_ORG_SUBCODE)
   m_sCurNode = m_ArrOrg(Row, CN_ORG_ID)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Refresh_Info")
   Err.Raise gErrhandler.LastErrNo, "Refresh_Info", gErrhandler.LastErrMsg
End Sub

Private Sub cmdTaskbar_Click(Index As Integer)
On Error GoTo ErrHandle
Dim s As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0 'Add Org
         Call Org_Add
         
      Case 1 'Edit Org
         Call Org_Edit
            
      Case 2 'Delete Org
         If Not Org_Delete(s) Then
            ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
         End If
         
      Case 3 'Order Org
         If Not Org_Order(s) Then
            ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
         End If
         
      Case 4 'Change Org
         Call Org_ChangeCode
               
      Case 5 'Show History
         If Not Org_ShowHistory(s) Then
            ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
         End If
                  
      Case 6 'Exit
         mLock.UnlockUI
         Unload Me
         Exit Sub
   End Select

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdTaskbar_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub Form_Load()
On Error GoTo ErrHandle
Dim s As String
Dim arr(2) As String
   Set mLock = New clsLockUI
   mLock.Init Me
   
   Set m_ArrOrg = New CgrdArray
   m_ArrOrg.Init CN_COL_COUNT
   Theme_SetForm Me
   
   If Not g_LkOrg.QueryData Then
      ShowMsg g_LkOrg.ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If

   If Not g_LkOrgLevel.QueryData Then
      ShowMsg g_LkOrgLevel.ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If

   If Not g_LkProvince.QueryData Then
      ShowMsg g_LkProvince.ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If

   If Not g_LkRegion.QueryData Then
      ShowMsg g_LkRegion.ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   If Not g_LkOrgTask.QueryData Then
      ShowMsg g_LkOrgTask.ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   If Not g_LkOrgType.QueryData Then
      ShowMsg g_LkOrgType.ErrMsg, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   If Not List_Org(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   If Not Assign_Permission(s) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   
   arr(0) = "รายละเอียดทั่วไป"
   arr(1) = "รายละเอียดตำแหน่งหัวหน้าศูนย์เครื่องจักรกล"
   arr(2) = "รายละเอียดการเบิกจ่าย"
   tabPerm.InitTAB arr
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
   Set m_ArrOrg = Nothing
   RestoreStatus
   Set frmDOHSEC005 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub tvOrg_NodeClick(ByVal Node As MSComctlLib.Node)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Refresh_Info val(Node.Tag)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "tvOrg_NodeClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub tabPerm_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If tabPerm.SelectItem = 0 Then
      fraDetail.Item(0).Visible = True
      fraDetail.Item(1).Visible = False
      fraDetail.Item(2).Visible = False
   ElseIf tabPerm.SelectItem = 1 Then
      fraDetail.Item(1).Visible = True
      fraDetail.Item(0).Visible = False
      fraDetail.Item(2).Visible = False
   ElseIf tabPerm.SelectItem = 2 Then
      fraDetail.Item(1).Visible = False
      fraDetail.Item(0).Visible = False
      fraDetail.Item(2).Visible = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "tabPerm_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


