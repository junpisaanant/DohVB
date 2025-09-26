VERSION 5.00
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmDOHSEC005_2 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "รายละเอียดศูนย์เครื่องจักรกล"
   ClientHeight    =   5730
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   8295
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5730
   ScaleWidth      =   8295
   StartUpPosition =   1  'CenterOwner
   Begin DOHORG.ucrLookupOrg usrOrg 
      Height          =   375
      Left            =   -45
      TabIndex        =   0
      Top             =   120
      Width           =   6900
      _ExtentX        =   12171
      _ExtentY        =   661
      clr_bk          =   16777215
      clr_cap         =   16711680
      caption         =   "ศูนย์เครื่องจักรกล :"
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ตกลง"
      Height          =   360
      Index           =   0
      Left            =   2880
      MaskColor       =   &H80000012&
      TabIndex        =   30
      Top             =   5265
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "ยกเลิก"
      Height          =   360
      Index           =   1
      Left            =   4245
      MaskColor       =   &H80000012&
      TabIndex        =   31
      Top             =   5265
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin SmartUI.SUITabCtrl tabPerm 
      Height          =   4575
      Left            =   60
      TabIndex        =   1
      Top             =   600
      Width           =   8145
      _ExtentX        =   14367
      _ExtentY        =   8070
      enabled         =   "True"
      bordercolor     =   "0"
      backcolor       =   "16777215"
      captioncolor    =   "0"
      tabinactivecolor=   16438923
      Begin SmartUI.SUIFrame fraDetail 
         Height          =   4095
         Index           =   0
         Left            =   150
         TabIndex        =   32
         TabStop         =   0   'False
         Top             =   360
         Width           =   7845
         _ExtentX        =   13838
         _ExtentY        =   7223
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
         Begin VB.ComboBox cboOrgFundFlag 
            Height          =   315
            Left            =   6750
            Style           =   2  'Dropdown List
            TabIndex        =   42
            Top             =   3300
            Width           =   990
         End
         Begin VB.ComboBox cboOrgType 
            Height          =   315
            Left            =   5490
            Style           =   2  'Dropdown List
            TabIndex        =   41
            Top             =   930
            Width           =   2250
         End
         Begin VB.ComboBox cboCenter 
            Height          =   315
            Left            =   5490
            Style           =   2  'Dropdown List
            TabIndex        =   6
            Top             =   615
            Width           =   1260
         End
         Begin VB.ComboBox cboTask 
            Height          =   315
            Left            =   1980
            Style           =   2  'Dropdown List
            TabIndex        =   7
            Top             =   915
            Width           =   1995
         End
         Begin VB.ComboBox cboRegion 
            Height          =   315
            Left            =   1980
            Style           =   2  'Dropdown List
            TabIndex        =   15
            Top             =   2250
            Width           =   2250
         End
         Begin VB.ComboBox cboProvice 
            Height          =   315
            Left            =   5490
            Style           =   2  'Dropdown List
            TabIndex        =   16
            Top             =   2250
            Width           =   2250
         End
         Begin VB.ComboBox cboStatus 
            Height          =   315
            Left            =   1980
            Style           =   2  'Dropdown List
            TabIndex        =   19
            Top             =   3300
            Width           =   990
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   7
            Left            =   750
            TabIndex        =   11
            Top             =   1560
            Width           =   3465
            _ExtentX        =   6112
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "60"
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
            text            =   "ศรีจันทร์"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   3
            Left            =   45
            TabIndex        =   5
            Top             =   585
            Width           =   3555
            _ExtentX        =   6271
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
            captionwidth    =   "1900"
            caption         =   "ระดับศูนย์เครื่องจักรกล :"
            captioncolor    =   16711680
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
            text            =   "ส่วน แขวง"
            textcolor       =   0
            textbackcolor   =   -2147483643
            textdisablefgcolor=   0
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
            Index           =   0
            Left            =   45
            TabIndex        =   2
            Top             =   240
            Width           =   2745
            _ExtentX        =   4842
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "3"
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
            captioncolor    =   16711680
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
            text            =   "154"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483640
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   2
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   285
            Index           =   1
            Left            =   2760
            TabIndex        =   3
            Top             =   240
            Width           =   495
            _ExtentX        =   873
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "2"
            inputstyle      =   "8"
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
            text            =   "00"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483641
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   2
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   10
            Left            =   4260
            TabIndex        =   14
            Top             =   1890
            Width           =   1830
            _ExtentX        =   3228
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "5"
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
            text            =   "40000"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   13
            Left            =   630
            TabIndex        =   20
            Top             =   3630
            Width           =   7110
            _ExtentX        =   12541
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
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   2
            Left            =   3360
            TabIndex        =   4
            Top             =   240
            Width           =   4350
            _ExtentX        =   7673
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
            captionwidth    =   "1900"
            caption         =   "ชื่อศูนย์เครื่องจักรกล :"
            captioncolor    =   16711680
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
            text            =   "ศูนย์สร้างทางขอนแก่น"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   9
            Left            =   855
            TabIndex        =   13
            Top             =   1890
            Width           =   3360
            _ExtentX        =   5927
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "50"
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
            captionwidth    =   "1100"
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
            text            =   "เมือง"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   8
            Left            =   3540
            TabIndex        =   12
            Top             =   1560
            Width           =   4170
            _ExtentX        =   7355
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "50"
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
            text            =   "-"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   11
            Left            =   45
            TabIndex        =   17
            Top             =   2610
            Width           =   4650
            _ExtentX        =   8202
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "50"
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
            text            =   "-"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   12
            Left            =   45
            TabIndex        =   18
            Top             =   2940
            Width           =   4650
            _ExtentX        =   8202
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "50"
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
            text            =   "-"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   4
            Left            =   45
            TabIndex        =   8
            Top             =   1230
            Width           =   2640
            _ExtentX        =   4657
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
            text            =   "-"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   5
            Left            =   1650
            TabIndex        =   9
            Top             =   1230
            Width           =   2310
            _ExtentX        =   4075
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "10"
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
            text            =   "-"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   6
            Left            =   3840
            TabIndex        =   10
            Top             =   1230
            Width           =   3870
            _ExtentX        =   6826
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "50"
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
            text            =   "-"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin VB.Label lblOrgFundFlag 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "หน่วยงานในเงินทุนฯ (ศูนย์เครื่องจักรกล) :"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3750
            TabIndex        =   43
            Top             =   3330
            Width           =   2970
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทหน่วยงาน :"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4110
            TabIndex        =   40
            Top             =   990
            Width           =   1350
         End
         Begin VB.Label Label6 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ส่วนกลาง / ภูมิภาค : "
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3960
            TabIndex        =   37
            Top             =   660
            Width           =   1500
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทงาน :"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   690
            TabIndex        =   36
            Top             =   960
            Width           =   1260
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ภาค :"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   690
            TabIndex        =   35
            Top             =   2280
            Width           =   1260
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "จังหวัด :"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4260
            TabIndex        =   34
            Top             =   2280
            Width           =   1200
         End
         Begin VB.Label Label5 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "สถานะ :"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   690
            TabIndex        =   33
            Top             =   3330
            Width           =   1260
         End
      End
      Begin SmartUI.SUIFrame fraDetail 
         Height          =   4095
         Index           =   1
         Left            =   150
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   360
         Width           =   7845
         _ExtentX        =   13838
         _ExtentY        =   7223
         enabled         =   -1  'True
         borderstyle     =   1
         caption         =   "รายละเอียดตำแหน่งหัวหน้าศูนย์เครื่องจักรกล"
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
            Index           =   15
            Left            =   45
            TabIndex        =   22
            Top             =   765
            Width           =   7005
            _ExtentX        =   12356
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "40"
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
            captionwidth    =   "3500"
            caption         =   "ตำแหน่งหัวหน้าศูนย์เครื่องจักรกล(แบบย่อ) : "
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
            text            =   "ผอ.ขท.ขอนแก่น"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   14
            Left            =   45
            TabIndex        =   21
            Top             =   360
            Width           =   7005
            _ExtentX        =   12356
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "100"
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
            captionwidth    =   "3500"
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
            text            =   "ผู้อำนวยการแขวงการขอนแก่น"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483640
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
      End
      Begin SmartUI.SUIFrame fraDetail 
         Height          =   4095
         Index           =   2
         Left            =   150
         TabIndex        =   39
         TabStop         =   0   'False
         Top             =   360
         Width           =   7845
         _ExtentX        =   13838
         _ExtentY        =   7223
         enabled         =   -1  'True
         borderstyle     =   1
         caption         =   "รายละเอียดหน่วยงาน"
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
            Index           =   20
            Left            =   45
            TabIndex        =   27
            Top             =   1980
            Width           =   7005
            _ExtentX        =   12356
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
            text            =   "08006"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   21
            Left            =   30
            TabIndex        =   28
            Top             =   2385
            Width           =   7005
            _ExtentX        =   12356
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
            text            =   "15961"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   17
            Left            =   45
            TabIndex        =   24
            Top             =   765
            Width           =   7005
            _ExtentX        =   12356
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "50"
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
            caption         =   "เบิกจ่ายที่คลัง : "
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
            text            =   "จังหวัดขอนแก่น"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   16
            Left            =   45
            TabIndex        =   23
            Top             =   360
            Width           =   7005
            _ExtentX        =   12356
            _ExtentY        =   609
            enabled         =   "True"
            maxlength       =   "50"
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
            text            =   "ผู้อำนวยการศูนย์สร้างและบูรณะสะพานที่ 2 (ขอนแก่น)"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483640
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   18
            Left            =   45
            TabIndex        =   25
            Top             =   1170
            Width           =   7005
            _ExtentX        =   12356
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
            text            =   "4000"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   19
            Left            =   45
            TabIndex        =   26
            Top             =   1575
            Width           =   7005
            _ExtentX        =   12356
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
            text            =   "0800600017"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
         Begin SmartUI.SUITextCtrl txtOrg 
            Height          =   345
            Index           =   22
            Left            =   45
            TabIndex        =   29
            Top             =   2790
            Width           =   7005
            _ExtentX        =   12356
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
            text            =   "4101032427"
            textcolor       =   -2147483640
            textbackcolor   =   -2147483643
            textdisablefgcolor=   -2147483645
            textdisablebkcolor=   14737632
            textlockedcolor =   -2147483643
            textalignment   =   0
            bordercolor     =   -2147483640
            hinttext        =   ""
            tabonenter      =   -1  'True
            locked          =   0   'False
            appearance      =   0
         End
      End
   End
End
Attribute VB_Name = "frmDOHSEC005_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "frmDOHSEC005_2"
Private mLock As clsLockUI
Private m_OldMP As Long
Public Mode As eShowInfoType
Public RetVal As eRetValue

Public OrgIntType As String
Public OrgTask As String
Public OrgCenter As String
Public OrgLevel As String
Public OrgTypeCode As String
Public OrgCode As String
Public OrgSubCode As String
Public OrgName As String

Public ADDR_NO As String
Public ADDR_MOO As String
Public ADDR_BUILDING As String
Public ADDR_ROAD As String
Public ADDR_TUMBON As String
Public ADDR_AMPHUR As String
Public ADDR_POSTCODE As String
Public TEL As String
Public FAX As String
Public CHIEF_NAME As String
Public CHIEF_ABBR_NAME As String

Public PrvID As String
Public OrgPortion As String
Public OrgIDParent As String
Public Remark As String
Public Status As String

Public AGENT As String
Public FINANCE_PLACE As String
Public AREA_CODE As String
Public FUND_CODE As String
Public FUND_ORG_CODE As String
Public FUND_ACC_CODE As String
Public TAX_ID As String
Public ORG_FUND_FLAG As String

Private Function Validate_Data(ByRef ErrMsg As String, Obj As Object) As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   
   Validate_Data = False
   
   For i = txtOrg.LBound To txtOrg.UBound
      txtOrg(i).Text = Trim(txtOrg(i).Text)
   Next i
   'ORG_ID_PARENT
   If Not usrOrg.isValidCode Then
      Set Obj = usrOrg
      ErrMsg = ERR_FormatMsg(MSG_ORG_ERR_0061, "รหัสหน่วยงาน")
      Exit Function
   End If
   OrgIDParent = usrOrg.ORG_ID
   'ORG_CODE
   If Not Validate_Range(txtOrg(0).Text, 3, 3, "รหัสหน่วยงาน", ErrMsg) Then
      Set Obj = txtOrg(0)
      Exit Function
   End If
   OrgCode = txtOrg(0).Text
   
   'ORG_SUBCODE
   If Not Validate_Range(txtOrg(1).Text, 2, 2, "รหัสย่อยหน่วยงาน", ErrMsg) Then
      Set Obj = txtOrg(1)
      Exit Function
   End If
   OrgSubCode = txtOrg(1).Text
   
   'ORG_NAME
   If Not Validate_Range(txtOrg(2).Text, 1, 250, "ชื่อศูนย์เครื่องจักร", ErrMsg) Then
      Set Obj = txtOrg(2)
      Exit Function
   End If
   OrgName = txtOrg(2).Text
   
   'ORG_CENTER
   If cboCenter.ListIndex < 0 Then
      ErrMsg = MSG_ORG_ERR_0021
      Set Obj = cboCenter
      Exit Function
   End If
   OrgCenter = g_LkOrgCenter.ValueEx(cboCenter.ItemData(cboCenter.ListIndex), "CODE")
   
   'ORG_TASK
   If cboTask.ListIndex < 0 Then
      ErrMsg = MSG_ORG_ERR_0022
      Set Obj = cboTask
      Exit Function
   End If
   OrgTask = g_LkOrgTask.ValueEx(cboTask.ItemData(cboTask.ListIndex), "ORG_TASK_CODE")
   
   'ORG_TYPE
   If cboOrgType.ListIndex < 0 Then
      ErrMsg = MSG_ORG_ERR_0022
      Set Obj = cboOrgType
      Exit Function
   End If
   OrgTypeCode = g_LkOrgType.ValueEx(cboOrgType.ItemData(cboOrgType.ListIndex), "ORG_TYPE_CODE")
   
   'ADDR_NO
   If Not Validate_Range(txtOrg(4).Text, 0, 20, "เลขที่", ErrMsg) Then
      Set Obj = txtOrg(4)
      Exit Function
   End If
   ADDR_NO = txtOrg(4).Text
   
   'ADDR_MOO
   If Not Validate_Range(txtOrg(5).Text, 0, 10, "หมู่", ErrMsg) Then
      Set Obj = txtOrg(5)
      Exit Function
   End If
   ADDR_MOO = txtOrg(5).Text
   
   
    'ADDR_BUILDING
   If Not Validate_Range(txtOrg(6).Text, 0, 50, "อาคาร/หมู่บ้าน", ErrMsg) Then
      Set Obj = txtOrg(6)
      Exit Function
   End If
   ADDR_BUILDING = txtOrg(6).Text
   
    'ADDR_ROAD
   If Not Validate_Range(txtOrg(7).Text, 0, 60, "ถนน", ErrMsg) Then
      Set Obj = txtOrg(7)
      Exit Function
   End If
   ADDR_ROAD = txtOrg(7).Text
   
    'ADDR_TUMBON
   If Not Validate_Range(txtOrg(8).Text, 0, 50, "ตำบล/แขวง", ErrMsg) Then
      Set Obj = txtOrg(8)
      Exit Function
   End If
   ADDR_TUMBON = txtOrg(8).Text
   
   'ADDR_AMPHUR
   If Not Validate_Range(txtOrg(9).Text, 0, 50, "อำเภอ/เขต", ErrMsg) Then
      Set Obj = txtOrg(9)
      Exit Function
   End If
   ADDR_AMPHUR = txtOrg(9).Text
   
   'ADDR_POSTCODE
   If Len(txtOrg(10).Text) > 0 Then
      If Not Validate_Range(txtOrg(10).Text, 5, 5, "รหัสไปรษณีย์", ErrMsg) Then
         Set Obj = txtOrg(10)
         Exit Function
      End If
   End If
   ADDR_POSTCODE = txtOrg(10).Text
   
    'TEL
   If Not Validate_Range(txtOrg(11).Text, 0, 50, "เบอร์โทรศัพท์", ErrMsg) Then
      Set Obj = txtOrg(11)
      Exit Function
   End If
   TEL = txtOrg(11).Text
   
    'FAX
   If Not Validate_Range(txtOrg(12).Text, 0, 50, "แฟกซ์", ErrMsg) Then
      Set Obj = txtOrg(12)
      Exit Function
   End If
   FAX = txtOrg(12).Text
   
    'Remark
   If Not Validate_Range(txtOrg(13).Text, 0, 250, "หมายเหตุ", ErrMsg) Then
      Set Obj = txtOrg(13)
      Exit Function
   End If
   Remark = txtOrg(13).Text
   
    'CHIEF_NAME
   If Not Validate_Range(txtOrg(14).Text, 0, 100, "ตำแหน่งหัวหน้าศูนย์เครื่องจักรกล", ErrMsg) Then
      Set Obj = txtOrg(14)
      Exit Function
   End If
   CHIEF_NAME = txtOrg(14).Text
   
    'CHIEF_ABBR_NAME
   If Not Validate_Range(txtOrg(15).Text, 0, 40, "ตำแหน่งหัวหน้าศูนย์เครื่องจักรกล(แบบย่อ)", ErrMsg) Then
      Set Obj = txtOrg(15)
      Exit Function
   End If
   CHIEF_ABBR_NAME = txtOrg(15).Text
   
    'AGENT
   If Not Validate_Range(txtOrg(16).Text, 0, 50, "ผู้เบิกจ่ายเงิน", ErrMsg) Then
      Set Obj = txtOrg(16)
      Exit Function
   End If
   AGENT = txtOrg(16).Text
   
    'FINANCE_PLACE
   If Not Validate_Range(txtOrg(17).Text, 0, 50, "เบิกจ่ายที่คลัง", ErrMsg) Then
      Set Obj = txtOrg(17)
      Exit Function
   End If
   FINANCE_PLACE = txtOrg(17).Text
   
   'AREA_CODE
   If Not Validate_Range(txtOrg(18).Text, 0, 20, "รหัสเขตท้องที่", ErrMsg) Then
      Set Obj = txtOrg(18)
      Exit Function
   End If
   AREA_CODE = txtOrg(18).Text
   
   'FUND_CODE
   If Not Validate_Range(txtOrg(19).Text, 0, 20, "รหัสศูนย์ต้นทุน", ErrMsg) Then
      Set Obj = txtOrg(19)
      Exit Function
   End If
   FUND_CODE = txtOrg(19).Text
   
   'FUND_ORG_CODE
   If Not Validate_Range(txtOrg(20).Text, 0, 20, "รหัสหน่วยงาน", ErrMsg) Then
      Set Obj = txtOrg(20)
      Exit Function
   End If
   FUND_ORG_CODE = txtOrg(20).Text
   
   'FUND_ACC_CODE
   If Not Validate_Range(txtOrg(21).Text, 0, 20, "รหัสบัญชีย่อย", ErrMsg) Then
      Set Obj = txtOrg(21)
      Exit Function
   End If
   FUND_ACC_CODE = txtOrg(21).Text
   
   'TAX_ID
   If Not Validate_Range(txtOrg(22).Text, 0, 20, "เลขประจำตัวผู้เสียภาษีอากร", ErrMsg) Then
      Set Obj = txtOrg(22)
      Exit Function
   End If
   TAX_ID = txtOrg(22).Text

   
   'ORG_PORTION
   If cboRegion.ListIndex < 0 Then
      ErrMsg = MSG_ORG_ERR_0023
      Set Obj = cboRegion
      Exit Function
   End If
   OrgPortion = g_LkRegion.ValueEx(cboRegion.ItemData(cboRegion.ListIndex), "REGION_CODE")
   
   'ORG_PROVEINCE
   If cboProvice.ListIndex < 0 Then
      ErrMsg = MSG_ORG_ERR_0024
      Set Obj = cboProvice
      Exit Function
   End If
   PrvID = g_LkProvince.ValueEx(cboProvice.ItemData(cboProvice.ListIndex), "PRV_ID")
   
   'STATUS
   If cboStatus.ListIndex < 0 Then
      ErrMsg = MSG_ORG_ERR_0025
      Set Obj = cboStatus
      Exit Function
   End If
   Status = g_lkStatus.ValueEx(cboStatus.ItemData(cboStatus.ListIndex), "CODE")
   
   'ORG_FUND_FLAG
   If cboOrgFundFlag.ListIndex < 0 Then
      ErrMsg = "กรุณาเลือกหน่วยงานนอกเงินทุนฯ (ศูนย์เครื่องจักรกล)"
      Set Obj = cboOrgFundFlag
      Exit Function
   End If
   
   If cboOrgFundFlag.ListIndex = 0 Then
      ORG_FUND_FLAG = "Y"
   ElseIf cboOrgFundFlag.ListIndex = 1 Then
      ORG_FUND_FLAG = "N"
   End If

   Validate_Data = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   Err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function

Private Sub cboRegion_Click()
On Error GoTo ErrHandle
   Dim code As String
   Dim i As Long
   
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If cboRegion.ListIndex < 0 Then
      cboProvice.Clear
   Else
      code = g_LkRegion.ValueEx(cboRegion.ItemData(cboRegion.ListIndex), "REGION_CODE")
      cboProvice.Clear
      For i = 0 To g_LkProvince.Count - 1
         If g_LkProvince.ValueEx(i, "REGION_CODE") = code And g_LkProvince.ValueEx(i, "STATUS") = CODE_STATUS_E Then
            cboProvice.AddItem g_LkProvince.ValueEx(i, "PRV_NAME")
            cboProvice.ItemData(cboProvice.NewIndex) = i
            If g_LkProvince.ValueEx(i, "PRV_ID") = PrvID Then
               cboProvice.ListIndex = cboProvice.NewIndex
            End If
         End If
         cboProvice.ListIndex = -1
      Next i
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRegion_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
Dim s As String
Dim Obj As Object
   If Not mLock.LockUI Then
      Exit Sub
   End If


   If Index = 0 Then 'OK
      If Not Validate_Data(s, Obj) Then
         ShowMsg s, vbInformation
         mLock.UnlockUI
         Obj.SetFocus
         Exit Sub
      End If
      RetVal = ev_RET_OK
   Else
      RetVal = ev_RET_CANCEL
   End If
   Me.Hide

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

Private Sub Form_Activate()
On Error GoTo ErrHandle
Static f As Long
   If f = 0 Then
      f = 1
      txtOrg(0).SetFocus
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

   Dim i As Long
   Dim s As String
   Dim arr(2) As String
   m_OldMP = Screen.MousePointer
   Set mLock = New clsLockUI
   Theme_SetForm Me
   
   usrOrg.ORG_LEVEL = Get_OrgUpperLevel(OrgLevel)
   txtOrg(0).MaxLength = 3
   txtOrg(1).MaxLength = 2
   'Assign UI
   If Mode = ifAddNew Then
      'cmdOrg.Visible = False
      usrOrg.Enabled = False
   ElseIf Mode = ifEdit Then
      If OrgLevel = "D" Or OrgLevel = "R" Or OrgIntType = "E" Then
         'cmdOrg.Visible = False
         usrOrg.Enabled = False
      Else
         usrOrg.Enabled = True
         usrOrg.ORG_INT_TYPE = "I"
      End If
   End If
   If Not usrOrg.GetOrg(s, OrgIDParent) Then
      ShowMsg s, vbInformation, g_SASC.fmtDBErrMsg
   End If
   'Assign Textbox
   txtOrg(0).Text = OrgCode
   txtOrg(1).Text = OrgSubCode
   txtOrg(2).Text = OrgName
   txtOrg(3).Text = g_LkOrgLevel(OrgLevel, "ORG_LEVEL_NAME")
   
   txtOrg(4).Text = ADDR_NO
   txtOrg(5).Text = ADDR_MOO
   txtOrg(6).Text = ADDR_BUILDING
   txtOrg(7).Text = ADDR_ROAD
   txtOrg(8).Text = ADDR_TUMBON
   txtOrg(9).Text = ADDR_AMPHUR
   txtOrg(10).Text = ADDR_POSTCODE
   txtOrg(11).Text = TEL
   txtOrg(12).Text = FAX
   txtOrg(13).Text = Remark
   
   txtOrg(14).Text = CHIEF_NAME
   txtOrg(15).Text = CHIEF_ABBR_NAME
   
   txtOrg(16).Text = AGENT
   txtOrg(17).Text = FINANCE_PLACE
   txtOrg(18).Text = AREA_CODE
   txtOrg(19).Text = FUND_CODE
   txtOrg(20).Text = FUND_ORG_CODE
   txtOrg(21).Text = FUND_ACC_CODE
   txtOrg(22).Text = TAX_ID

   'Init ComboList
   cboCenter.Clear
   cboCenter.AddItem MSG_ORG_CENTER_Y
   cboCenter.ItemData(cboCenter.NewIndex) = 0
   cboCenter.AddItem MSG_ORG_CENTER_N
   cboCenter.ItemData(cboCenter.NewIndex) = 1
   
   cboOrgFundFlag.Clear
   cboOrgFundFlag.AddItem "ใช่"
   cboOrgFundFlag.AddItem "ไม่ใช่"
   
   If ORG_FUND_FLAG = "Y" Then
      cboOrgFundFlag.ListIndex = 0
   ElseIf ORG_FUND_FLAG = "N" Then
      cboOrgFundFlag.ListIndex = 1
   End If
   
   If OrgCenter = CODE_ORG_CENTER_Y Then
      cboCenter.ListIndex = 0
   ElseIf OrgCenter = CODE_ORG_CENTER_N Then
      cboCenter.ListIndex = 1
   End If
   
   cboTask.Clear
   For i = 0 To g_LkOrgTask.Count - 1
      cboTask.AddItem g_LkOrgTask.ValueEx(i, "ORG_TASK_NAME")
      cboTask.ItemData(cboTask.NewIndex) = i
      If g_LkOrgTask.ValueEx(i, "ORG_TASK_NAME") = OrgTask Then
         cboTask.ListIndex = cboTask.NewIndex
      End If
   Next i
   
   '********** Combo DOH_ORG_TYPE **********'
   cboOrgType.Clear
   For i = 0 To g_LkOrgType.Count - 1
      cboOrgType.AddItem g_LkOrgType.ValueEx(i, "ORG_TYPE_NAME")
      cboOrgType.ItemData(cboOrgType.NewIndex) = i
      If g_LkOrgType.ValueEx(i, "ORG_TYPE_CODE") = OrgTypeCode Then
         cboOrgType.ListIndex = cboOrgType.NewIndex
      End If
   Next i
   
   cboRegion.Clear
   For i = 0 To g_LkRegion.Count - 1
      If g_LkRegion.ValueEx(i, "STATUS") = CODE_STATUS_E Then
         cboRegion.AddItem g_LkRegion.ValueEx(i, "REGION_NAME")
         cboRegion.ItemData(cboRegion.NewIndex) = i
         If g_LkRegion.ValueEx(i, "REGION_CODE") = OrgPortion Then
            cboRegion.ListIndex = cboRegion.NewIndex
         End If
      End If
   Next i
   
   cboProvice.Clear
   If Len(OrgPortion) > 0 Then
      For i = 0 To g_LkProvince.Count - 1
         If g_LkProvince.ValueEx(i, "REGION_CODE") = OrgPortion _
            And g_LkProvince.ValueEx(i, "STATUS") = CODE_STATUS_E Then
            cboProvice.AddItem g_LkProvince.ValueEx(i, "PRV_NAME")
            cboProvice.ItemData(cboProvice.NewIndex) = i
            If g_LkProvince.ValueEx(i, "PRV_ID") = PrvID Then
               cboProvice.ListIndex = cboProvice.NewIndex
            End If
         End If
      Next i
   End If
   
   cboStatus.Clear
   For i = 0 To g_lkStatus.Count - 1
      cboStatus.AddItem g_lkStatus.ValueEx(i, "DESC")
      cboStatus.ItemData(cboStatus.NewIndex) = i
      If g_lkStatus.ValueEx(i, "CODE") = Status Then
         cboStatus.ListIndex = cboStatus.NewIndex
      End If
   Next i
   If Mode = ifAddNew Then
      cboStatus.ListIndex = 0
      cboStatus.Locked = True
      cboStatus.BackColor = txtOrg(3).TextDisableBkColor
   End If
   Screen.MousePointer = vbDefault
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

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
On Error GoTo ErrHandle

   If UnloadMode = vbFormControlMenu Then
      RetVal = ev_RET_CANCEL
      Cancel = True
      Me.Hide
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_QueryUnload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Screen.MousePointer = m_OldMP
   Set frmDOHSEC005_2 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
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
      fraDetail.Item(2).Visible = True
      fraDetail.Item(1).Visible = False
      fraDetail.Item(0).Visible = False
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
