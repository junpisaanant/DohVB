VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSR341 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   9360
   ClientLeft      =   135
   ClientTop       =   1650
   ClientWidth     =   13590
   LinkTopic       =   "Form1"
   ScaleHeight     =   9360
   ScaleWidth      =   13590
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "314"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   16
      Left            =   13155
      TabIndex        =   215
      Top             =   7260
      Width           =   4965
      Begin VB.CommandButton Command8 
         Caption         =   "..."
         Height          =   315
         Left            =   2925
         TabIndex        =   217
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin VB.ComboBox Combo3 
         Height          =   315
         ItemData        =   "frmEMSR341.frx":0000
         Left            =   1590
         List            =   "frmEMSR341.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   216
         Top             =   1665
         Width           =   1710
      End
      Begin MSMask.MaskEdBox MaskEdBox9 
         Height          =   300
         Left            =   1605
         TabIndex        =   218
         Top             =   1245
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label Label41 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         Height          =   255
         Left            =   120
         TabIndex        =   220
         Top             =   1245
         Width           =   1455
      End
      Begin VB.Label Label38 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำเดือน"
         Height          =   255
         Left            =   240
         TabIndex        =   219
         Top             =   1695
         Width           =   1275
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "313"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   15
      Left            =   12495
      TabIndex        =   210
      Top             =   7260
      Width           =   4965
      Begin VB.CommandButton Command1 
         Caption         =   "..."
         Height          =   315
         Left            =   2415
         TabIndex        =   211
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin EMS.SmartTextBox SmartTextBox7 
         Height          =   315
         Left            =   2850
         TabIndex        =   212
         Top             =   1245
         Width           =   1950
         _extentx        =   3440
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0004
         textfont        =   "frmEMSR341.frx":0030
      End
      Begin MSMask.MaskEdBox MaskEdBox7 
         Height          =   285
         Left            =   1605
         TabIndex        =   213
         Top             =   1245
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label35 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   285
         TabIndex        =   214
         Top             =   1245
         Width           =   1290
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "312"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   14
      Left            =   11805
      TabIndex        =   195
      Top             =   7260
      Width           =   4965
      Begin VB.CommandButton Command9 
         Caption         =   "..."
         Height          =   315
         Left            =   2415
         TabIndex        =   199
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin VB.CommandButton cmdDate_302 
         Height          =   315
         Index           =   13
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   198
         TabStop         =   0   'False
         Top             =   2130
         Width           =   375
      End
      Begin VB.CommandButton cmdDate_302 
         Height          =   315
         Index           =   12
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   197
         TabStop         =   0   'False
         Top             =   1725
         Width           =   375
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         ItemData        =   "frmEMSR341.frx":005C
         Left            =   1590
         List            =   "frmEMSR341.frx":005E
         Style           =   2  'Dropdown List
         TabIndex        =   196
         Top             =   2565
         Width           =   1710
      End
      Begin EMS.SmartTextBox SmartTextBox8 
         Height          =   315
         Left            =   2850
         TabIndex        =   200
         Top             =   1245
         Width           =   1950
         _extentx        =   3440
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0060
         textfont        =   "frmEMSR341.frx":008C
      End
      Begin MSMask.MaskEdBox MaskEdBox5 
         Height          =   285
         Left            =   1605
         TabIndex        =   201
         Top             =   1245
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate_302 
         Height          =   300
         Index           =   12
         Left            =   1605
         TabIndex        =   202
         Top             =   1725
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate_302 
         Height          =   300
         Index           =   13
         Left            =   1605
         TabIndex        =   203
         Top             =   2145
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label39 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   285
         TabIndex        =   207
         Top             =   1245
         Width           =   1290
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Index           =   13
         Left            =   1275
         TabIndex        =   206
         Top             =   2190
         Width           =   255
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่  จาก "
         Height          =   255
         Index           =   12
         Left            =   360
         TabIndex        =   205
         Top             =   1725
         Width           =   1215
      End
      Begin VB.Label Label28 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทการเครื่องจักรกล"
         Height          =   255
         Left            =   240
         TabIndex        =   204
         Top             =   2595
         Width           =   1275
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "311"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   13
      Left            =   11025
      TabIndex        =   187
      Top             =   7260
      Width           =   4965
      Begin VB.ComboBox Combo2 
         Height          =   315
         ItemData        =   "frmEMSR341.frx":00B8
         Left            =   1590
         List            =   "frmEMSR341.frx":00BA
         Style           =   2  'Dropdown List
         TabIndex        =   208
         Top             =   2040
         Width           =   1710
      End
      Begin VB.CommandButton cmdDate_302 
         Height          =   315
         Index           =   11
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   189
         TabStop         =   0   'False
         Top             =   1620
         Width           =   375
      End
      Begin VB.CommandButton cmdDate_302 
         Height          =   315
         Index           =   10
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   188
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin EMS.SmartTextBox SmartTextBox5 
         Height          =   315
         Left            =   3375
         TabIndex        =   190
         Top             =   1245
         Width           =   1950
         _extentx        =   3440
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":00BC
         textfont        =   "frmEMSR341.frx":00E8
      End
      Begin MSMask.MaskEdBox mskDate_302 
         Height          =   300
         Index           =   10
         Left            =   1605
         TabIndex        =   191
         Top             =   1245
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate_302 
         Height          =   300
         Index           =   11
         Left            =   1605
         TabIndex        =   192
         Top             =   1635
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label37 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทการเครื่องจักรกล"
         Height          =   255
         Left            =   240
         TabIndex        =   209
         Top             =   2070
         Width           =   1275
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Index           =   11
         Left            =   1275
         TabIndex        =   194
         Top             =   1680
         Width           =   255
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่  จาก "
         Height          =   255
         Index           =   10
         Left            =   360
         TabIndex        =   193
         Top             =   1245
         Width           =   1215
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "309"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   12
      Left            =   10275
      TabIndex        =   178
      Top             =   7260
      Width           =   4965
      Begin VB.CommandButton cmdDate_302 
         Height          =   315
         Index           =   9
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   180
         TabStop         =   0   'False
         Top             =   2130
         Width           =   375
      End
      Begin VB.CommandButton cmdDate_302 
         Height          =   315
         Index           =   8
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   179
         TabStop         =   0   'False
         Top             =   1725
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate_302 
         Height          =   300
         Index           =   8
         Left            =   1605
         TabIndex        =   181
         Top             =   1725
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox SmartTextBox6 
         Height          =   315
         Left            =   1605
         TabIndex        =   182
         Top             =   1245
         Width           =   1260
         _extentx        =   2223
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0114
         textfont        =   "frmEMSR341.frx":0140
         alignment       =   2
         alignment       =   2
      End
      Begin MSMask.MaskEdBox mskDate_302 
         Height          =   300
         Index           =   9
         Left            =   1605
         TabIndex        =   186
         Top             =   2145
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Index           =   9
         Left            =   1275
         TabIndex        =   185
         Top             =   2190
         Width           =   255
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่  จาก "
         Height          =   255
         Index           =   8
         Left            =   360
         TabIndex        =   184
         Top             =   1725
         Width           =   1215
      End
      Begin VB.Label Label32 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทใบสั่งบริการ"
         Height          =   255
         Left            =   120
         TabIndex        =   183
         Top             =   1260
         Width           =   1455
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "308"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   11
      Left            =   9465
      TabIndex        =   168
      Top             =   7260
      Width           =   4965
      Begin VB.CommandButton cmdDate_302 
         Height          =   315
         Index           =   7
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   171
         TabStop         =   0   'False
         Top             =   2130
         Width           =   375
      End
      Begin VB.CommandButton cmdDate_302 
         Height          =   315
         Index           =   6
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   170
         TabStop         =   0   'False
         Top             =   1725
         Width           =   375
      End
      Begin VB.CommandButton Command5 
         Caption         =   "..."
         Height          =   315
         Left            =   2925
         TabIndex        =   169
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin MSMask.MaskEdBox mskDate_302 
         Height          =   300
         Index           =   6
         Left            =   1605
         TabIndex        =   172
         Top             =   1725
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate_302 
         Height          =   300
         Index           =   7
         Left            =   1605
         TabIndex        =   173
         Top             =   2145
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox6 
         Height          =   300
         Left            =   1605
         TabIndex        =   176
         Top             =   1245
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label Label34 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         Height          =   255
         Left            =   120
         TabIndex        =   177
         Top             =   1245
         Width           =   1455
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Index           =   7
         Left            =   1275
         TabIndex        =   175
         Top             =   2190
         Width           =   255
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่  จาก "
         Height          =   255
         Index           =   6
         Left            =   360
         TabIndex        =   174
         Top             =   1725
         Width           =   1215
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "307"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   10
      Left            =   8745
      TabIndex        =   161
      Top             =   7260
      Width           =   4965
      Begin VB.CommandButton Command6 
         Caption         =   "..."
         Height          =   315
         Left            =   2415
         TabIndex        =   162
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin EMS.SmartTextBox SmartTextBox3 
         Height          =   315
         Left            =   2850
         TabIndex        =   163
         Top             =   1245
         Width           =   1950
         _extentx        =   3440
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":016C
         textfont        =   "frmEMSR341.frx":0198
      End
      Begin MSMask.MaskEdBox MaskEdBox4 
         Height          =   285
         Left            =   1605
         TabIndex        =   164
         Top             =   1245
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox SmartTextBox4 
         Height          =   315
         Left            =   1605
         TabIndex        =   166
         Top             =   1650
         Width           =   1260
         _extentx        =   2223
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":01C4
         textfont        =   "frmEMSR341.frx":01F0
         alignment       =   2
         alignment       =   2
      End
      Begin VB.Label Label27 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เปอร์เซ็นต์"
         Height          =   255
         Left            =   120
         TabIndex        =   167
         Top             =   1665
         Width           =   1455
      End
      Begin VB.Label Label33 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   285
         TabIndex        =   165
         Top             =   1245
         Width           =   1290
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "304"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   9
      Left            =   8070
      TabIndex        =   147
      Top             =   7260
      Width           =   4965
      Begin VB.CommandButton Command4 
         Caption         =   "..."
         Height          =   315
         Left            =   2415
         TabIndex        =   151
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin VB.CommandButton cmdDate_302 
         Height          =   315
         Index           =   5
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   150
         TabStop         =   0   'False
         Top             =   2130
         Width           =   375
      End
      Begin VB.CommandButton cmdDate_302 
         Height          =   315
         Index           =   4
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   149
         TabStop         =   0   'False
         Top             =   1725
         Width           =   375
      End
      Begin VB.CommandButton Command2 
         Caption         =   "..."
         Height          =   315
         Left            =   2925
         TabIndex        =   148
         TabStop         =   0   'False
         Top             =   2565
         Width           =   375
      End
      Begin EMS.SmartTextBox SmartTextBox2 
         Height          =   315
         Left            =   2850
         TabIndex        =   152
         Top             =   1245
         Width           =   1950
         _extentx        =   3440
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":021C
         textfont        =   "frmEMSR341.frx":0248
      End
      Begin MSMask.MaskEdBox MaskEdBox2 
         Height          =   285
         Left            =   1605
         TabIndex        =   153
         Top             =   1245
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate_302 
         Height          =   300
         Index           =   4
         Left            =   1605
         TabIndex        =   154
         Top             =   1725
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate_302 
         Height          =   300
         Index           =   5
         Left            =   1605
         TabIndex        =   155
         Top             =   2145
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MaskEdBox3 
         Height          =   300
         Left            =   1605
         TabIndex        =   156
         Top             =   2565
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin VB.Label Label31 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   285
         TabIndex        =   160
         Top             =   1245
         Width           =   1290
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Index           =   5
         Left            =   1275
         TabIndex        =   159
         Top             =   2190
         Width           =   255
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่  จาก "
         Height          =   255
         Index           =   4
         Left            =   360
         TabIndex        =   158
         Top             =   1725
         Width           =   1215
      End
      Begin VB.Label Label29 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         Height          =   255
         Left            =   120
         TabIndex        =   157
         Top             =   2565
         Width           =   1455
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "303_310"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   8
      Left            =   8685
      TabIndex        =   136
      Top             =   3435
      Width           =   4965
      Begin VB.CommandButton Command3 
         Caption         =   "..."
         Height          =   315
         Left            =   2415
         TabIndex        =   139
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin VB.CommandButton cmdDate_302 
         Height          =   315
         Index           =   3
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   138
         TabStop         =   0   'False
         Top             =   2130
         Width           =   375
      End
      Begin VB.CommandButton cmdDate_302 
         Height          =   315
         Index           =   2
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   137
         TabStop         =   0   'False
         Top             =   1725
         Width           =   375
      End
      Begin EMS.SmartTextBox SmartTextBox1 
         Height          =   315
         Left            =   2850
         TabIndex        =   140
         Top             =   1245
         Width           =   1950
         _extentx        =   3440
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0274
         textfont        =   "frmEMSR341.frx":02A0
      End
      Begin MSMask.MaskEdBox MaskEdBox1 
         Height          =   285
         Left            =   1605
         TabIndex        =   141
         Top             =   1245
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate_302 
         Height          =   300
         Index           =   2
         Left            =   1605
         TabIndex        =   142
         Top             =   1725
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate_302 
         Height          =   300
         Index           =   3
         Left            =   1605
         TabIndex        =   143
         Top             =   2145
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label30 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   285
         TabIndex        =   146
         Top             =   1245
         Width           =   1290
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Index           =   3
         Left            =   1275
         TabIndex        =   145
         Top             =   2190
         Width           =   255
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่  จาก "
         Height          =   255
         Index           =   2
         Left            =   360
         TabIndex        =   144
         Top             =   1725
         Width           =   1215
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "302"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   7
      Left            =   6465
      TabIndex        =   117
      Top             =   3000
      Width           =   4965
      Begin VB.ComboBox cboJobType_302 
         Height          =   315
         ItemData        =   "frmEMSR341.frx":02CC
         Left            =   1590
         List            =   "frmEMSR341.frx":02CE
         Style           =   2  'Dropdown List
         TabIndex        =   134
         Top             =   3420
         Width           =   1710
      End
      Begin VB.CommandButton cmdP104_302 
         Height          =   315
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   133
         TabStop         =   0   'False
         Top             =   2985
         Width           =   375
      End
      Begin VB.CommandButton cmdMachineID_302 
         Caption         =   "..."
         Height          =   315
         Left            =   2925
         TabIndex        =   128
         TabStop         =   0   'False
         Top             =   2565
         Width           =   375
      End
      Begin VB.CommandButton cmdDate_302 
         Height          =   315
         Index           =   0
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   123
         TabStop         =   0   'False
         Top             =   1725
         Width           =   375
      End
      Begin VB.CommandButton cmdDate_302 
         Height          =   315
         Index           =   1
         Left            =   2925
         Style           =   1  'Graphical
         TabIndex        =   122
         TabStop         =   0   'False
         Top             =   2130
         Width           =   375
      End
      Begin VB.CommandButton cmdFindOrg_302 
         Caption         =   "..."
         Height          =   315
         Left            =   2415
         TabIndex        =   118
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOrgDesc_302 
         Height          =   315
         Left            =   2850
         TabIndex        =   119
         Top             =   1245
         Width           =   1950
         _extentx        =   3440
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":02D0
         textfont        =   "frmEMSR341.frx":02FC
      End
      Begin MSMask.MaskEdBox mskOrg_302 
         Height          =   285
         Left            =   1605
         TabIndex        =   120
         Top             =   1245
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate_302 
         Height          =   300
         Index           =   0
         Left            =   1605
         TabIndex        =   124
         Top             =   1725
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate_302 
         Height          =   300
         Index           =   1
         Left            =   1605
         TabIndex        =   125
         Top             =   2145
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskMachineID_302 
         Height          =   300
         Left            =   1605
         TabIndex        =   129
         Top             =   2565
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   18
         Mask            =   "##-#####-####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtP104_302 
         Height          =   315
         Left            =   1605
         TabIndex        =   131
         Top             =   2970
         Width           =   1260
         _extentx        =   2223
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0328
         textfont        =   "frmEMSR341.frx":0354
         alignment       =   2
         alignment       =   2
      End
      Begin VB.Label lblJobType_302 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทการใช้งาน"
         Height          =   255
         Left            =   240
         TabIndex        =   135
         Top             =   3450
         Width           =   1275
      End
      Begin VB.Label Label25 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ใบเบิก(พ.1-04)"
         Height          =   255
         Left            =   120
         TabIndex        =   132
         Top             =   2985
         Width           =   1455
      End
      Begin VB.Label lblMachineID 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเลขเครื่องจักรกล"
         Height          =   255
         Left            =   120
         TabIndex        =   130
         Top             =   2565
         Width           =   1455
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่  จาก "
         Height          =   255
         Index           =   0
         Left            =   360
         TabIndex        =   127
         Top             =   1725
         Width           =   1215
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         Height          =   255
         Index           =   1
         Left            =   1275
         TabIndex        =   126
         Top             =   2190
         Width           =   255
      End
      Begin VB.Label Label26 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน"
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   285
         TabIndex        =   121
         Top             =   1245
         Width           =   1290
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "510"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   4
      Left            =   4005
      TabIndex        =   67
      Top             =   7170
      Width           =   4965
      Begin VB.CommandButton cmdFindOrg_510 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2160
         TabIndex        =   71
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin VB.CommandButton cmdFindOrg_510 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2160
         TabIndex        =   70
         TabStop         =   0   'False
         Top             =   1800
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOrgDesc_510 
         Height          =   315
         Index           =   1
         Left            =   2640
         TabIndex        =   68
         Top             =   1770
         Width           =   2085
         _extentx        =   3678
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0380
         textfont        =   "frmEMSR341.frx":03AC
      End
      Begin EMS.SmartTextBox txtOrgDesc_510 
         Height          =   315
         Index           =   0
         Left            =   2640
         TabIndex        =   69
         Top             =   1245
         Width           =   2055
         _extentx        =   3625
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":03D8
         textfont        =   "frmEMSR341.frx":0404
      End
      Begin EMS.SmartTextBox txtYear_510 
         Height          =   315
         Left            =   1440
         TabIndex        =   72
         Top             =   780
         Width           =   645
         _extentx        =   1138
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0430
         textfont        =   "frmEMSR341.frx":045C
         alignment       =   2
         alignment       =   2
      End
      Begin MSMask.MaskEdBox mskOrg_510 
         Height          =   285
         Index           =   0
         Left            =   1440
         TabIndex        =   73
         Top             =   1245
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg_510 
         Height          =   285
         Index           =   1
         Left            =   1440
         TabIndex        =   74
         Top             =   1770
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label17 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   90
         TabIndex        =   77
         Top             =   810
         Width           =   1320
      End
      Begin VB.Label Label16 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน  จาก"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   76
         Top             =   1245
         Width           =   1290
      End
      Begin VB.Label Label15 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   150
         TabIndex        =   75
         Top             =   1815
         Width           =   1215
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "509"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   3
      Left            =   3210
      TabIndex        =   56
      Top             =   7170
      Width           =   4965
      Begin VB.CommandButton cmdEq_Type509 
         Caption         =   "..."
         Height          =   330
         Index           =   1
         Left            =   2160
         TabIndex        =   59
         TabStop         =   0   'False
         Top             =   1770
         Width           =   375
      End
      Begin VB.CommandButton cmdEq_Type509 
         Caption         =   "..."
         Height          =   330
         Index           =   0
         Left            =   2160
         TabIndex        =   58
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin EMS.SmartTextBox txtYear_509 
         Height          =   315
         Left            =   1440
         TabIndex        =   57
         Top             =   780
         Width           =   645
         _extentx        =   1138
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0488
         textfont        =   "frmEMSR341.frx":04B4
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtDescEq_Type_509 
         Height          =   315
         Index           =   0
         Left            =   2640
         TabIndex        =   60
         TabStop         =   0   'False
         Top             =   1245
         Width           =   2235
         _extentx        =   3942
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":04E0
         textfont        =   "frmEMSR341.frx":050C
      End
      Begin EMS.SmartTextBox txtEq_Type_509 
         Height          =   315
         Index           =   0
         Left            =   1440
         TabIndex        =   61
         Top             =   1245
         Width           =   660
         _extentx        =   1164
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0538
         textfont        =   "frmEMSR341.frx":0564
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtDescEq_Type_509 
         Height          =   315
         Index           =   1
         Left            =   2640
         TabIndex        =   62
         TabStop         =   0   'False
         Top             =   1800
         Width           =   2235
         _extentx        =   3942
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0590
         textfont        =   "frmEMSR341.frx":05BC
      End
      Begin EMS.SmartTextBox txtEq_Type_509 
         Height          =   315
         Index           =   1
         Left            =   1440
         TabIndex        =   63
         Top             =   1770
         Width           =   660
         _extentx        =   1164
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":05E8
         textfont        =   "frmEMSR341.frx":0614
         alignment       =   2
         alignment       =   2
      End
      Begin VB.Label Label13 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   150
         TabIndex        =   66
         Top             =   1815
         Width           =   1215
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
         Height          =   405
         Left            =   120
         TabIndex        =   65
         Top             =   1200
         Width           =   1290
      End
      Begin VB.Label Label11 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   90
         TabIndex        =   64
         Top             =   810
         Width           =   1320
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "507"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   2
      Left            =   2490
      TabIndex        =   44
      Top             =   7170
      Width           =   4965
      Begin EMS.SmartTextBox txtOrgDesc_507 
         Height          =   315
         Index           =   1
         Left            =   2640
         TabIndex        =   54
         Top             =   1770
         Width           =   2085
         _extentx        =   3678
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0640
         textfont        =   "frmEMSR341.frx":066C
      End
      Begin EMS.SmartTextBox txtOrgDesc_507 
         Height          =   315
         Index           =   0
         Left            =   2640
         TabIndex        =   53
         Top             =   1245
         Width           =   2055
         _extentx        =   3625
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0698
         textfont        =   "frmEMSR341.frx":06C4
      End
      Begin VB.CommandButton cmdFindOrg_507 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2160
         TabIndex        =   46
         TabStop         =   0   'False
         Top             =   1770
         Width           =   375
      End
      Begin VB.CommandButton cmdFindOrg_507 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2160
         TabIndex        =   45
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin EMS.SmartTextBox txtYear_507 
         Height          =   315
         Left            =   1440
         TabIndex        =   47
         Top             =   780
         Width           =   645
         _extentx        =   1138
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":06F0
         textfont        =   "frmEMSR341.frx":071C
         alignment       =   2
         alignment       =   2
      End
      Begin MSMask.MaskEdBox mskOrg_507 
         Height          =   285
         Index           =   0
         Left            =   1440
         TabIndex        =   50
         Top             =   1245
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg_507 
         Height          =   285
         Index           =   1
         Left            =   1440
         TabIndex        =   52
         Top             =   1770
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label7 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "จาก"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   50
         TabIndex        =   55
         Top             =   1395
         Width           =   1350
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   150
         TabIndex        =   51
         Top             =   1815
         Width           =   1215
      End
      Begin VB.Label lblOrgFrom_507 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน  จาก"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   49
         Top             =   1170
         Width           =   1290
      End
      Begin VB.Label Label6 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   90
         TabIndex        =   48
         Top             =   810
         Width           =   1320
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "505"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   1
      Left            =   1875
      TabIndex        =   21
      Top             =   7170
      Width           =   4965
      Begin VB.Frame fraOpt501 
         BackColor       =   &H00C0FFFF&
         Caption         =   "แบ่งตาม"
         Height          =   960
         Left            =   180
         TabIndex        =   40
         Top             =   360
         Width           =   4545
         Begin VB.OptionButton OptType 
            BackColor       =   &H00C0FFFF&
            Caption         =   "หน่วยงาน"
            Height          =   315
            Index           =   0
            Left            =   585
            TabIndex        =   42
            Top             =   405
            Value           =   -1  'True
            Width           =   1260
         End
         Begin VB.OptionButton OptType 
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสประเภทเครื่องจักรกล"
            Height          =   315
            Index           =   1
            Left            =   2160
            TabIndex        =   41
            Top             =   405
            Width           =   2160
         End
      End
      Begin VB.CommandButton cmdFindOrg_505 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2280
         TabIndex        =   35
         TabStop         =   0   'False
         Top             =   1890
         Width           =   375
      End
      Begin VB.CommandButton cmdFindOrg_505 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2280
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   2340
         Width           =   375
      End
      Begin VB.CommandButton cmdEqType_505 
         Caption         =   "..."
         Height          =   330
         Index           =   1
         Left            =   2250
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   3255
         Width           =   375
      End
      Begin VB.CommandButton cmdEqType_505 
         Caption         =   "..."
         Height          =   330
         Index           =   0
         Left            =   2250
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   2790
         Width           =   375
      End
      Begin EMS.SmartTextBox txtYear_505 
         Height          =   315
         Left            =   1575
         TabIndex        =   22
         Top             =   1500
         Width           =   645
         _extentx        =   1138
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0748
         textfont        =   "frmEMSR341.frx":0774
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtEqTypeDesc_505 
         Height          =   315
         Index           =   0
         Left            =   2685
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   2820
         Width           =   2100
         _extentx        =   3704
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":07A0
         textfont        =   "frmEMSR341.frx":07CC
      End
      Begin EMS.SmartTextBox txtEqType_505 
         Height          =   315
         Index           =   0
         Left            =   1575
         TabIndex        =   26
         Top             =   2820
         Width           =   615
         _extentx        =   1085
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":07F8
         textfont        =   "frmEMSR341.frx":0824
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtEqTypeDesc_505 
         Height          =   315
         Index           =   1
         Left            =   2685
         TabIndex        =   27
         TabStop         =   0   'False
         Top             =   3285
         Width           =   2100
         _extentx        =   3704
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0850
         textfont        =   "frmEMSR341.frx":087C
      End
      Begin EMS.SmartTextBox txtEqType_505 
         Height          =   315
         Index           =   1
         Left            =   1575
         TabIndex        =   28
         Top             =   3255
         Width           =   615
         _extentx        =   1085
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":08A8
         textfont        =   "frmEMSR341.frx":08D4
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtOrgDesc_505 
         Height          =   315
         Index           =   1
         Left            =   2700
         TabIndex        =   32
         Top             =   2340
         Width           =   2085
         _extentx        =   3678
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   16777215
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0900
         textfont        =   "frmEMSR341.frx":092C
      End
      Begin EMS.SmartTextBox txtOrgDesc_505 
         Height          =   315
         Index           =   0
         Left            =   2700
         TabIndex        =   33
         Top             =   1890
         Width           =   2085
         _extentx        =   3678
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   16777215
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0958
         textfont        =   "frmEMSR341.frx":0984
      End
      Begin MSMask.MaskEdBox mskOrg_505 
         Height          =   285
         Index           =   0
         Left            =   1575
         TabIndex        =   36
         Top             =   1920
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg_505 
         Height          =   285
         Index           =   1
         Left            =   1575
         TabIndex        =   37
         Top             =   2340
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "จาก"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   90
         TabIndex        =   43
         Top             =   2070
         Width           =   1440
      End
      Begin VB.Label Label36 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   600
         TabIndex        =   39
         Top             =   2385
         Width           =   915
      End
      Begin VB.Label lblOrgFrom 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน  จาก"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   90
         TabIndex        =   38
         Top             =   1860
         Width           =   1440
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   285
         TabIndex        =   31
         Top             =   3300
         Width           =   1215
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
         Height          =   405
         Left            =   255
         TabIndex        =   30
         Top             =   2775
         Width           =   1290
      End
      Begin VB.Label Label1 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   225
         TabIndex        =   29
         Top             =   1530
         Width           =   1320
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "503"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   5
      Left            =   1215
      TabIndex        =   78
      Top             =   7170
      Width           =   4965
      Begin VB.Frame Frame2 
         BackColor       =   &H00C0FFFF&
         Caption         =   "แยกตาม"
         Height          =   975
         Left            =   180
         TabIndex        =   101
         Top             =   1440
         Width           =   4545
         Begin VB.OptionButton OptRepair_503 
            BackColor       =   &H00C0FFFF&
            Caption         =   "หน่วยงานอื่นซ่อม"
            Height          =   375
            Index           =   1
            Left            =   2280
            TabIndex        =   103
            Top             =   350
            Width           =   1695
         End
         Begin VB.OptionButton OptRepair_503 
            BackColor       =   &H00C0FFFF&
            Caption         =   "ซ่อมเอง"
            Height          =   495
            Index           =   0
            Left            =   585
            TabIndex        =   102
            Top             =   300
            Value           =   -1  'True
            Width           =   1215
         End
      End
      Begin VB.CommandButton cmdEqType_503 
         Caption         =   "..."
         Height          =   330
         Index           =   0
         Left            =   2250
         TabIndex        =   85
         TabStop         =   0   'False
         Top             =   3750
         Width           =   375
      End
      Begin VB.CommandButton cmdEqType_503 
         Caption         =   "..."
         Height          =   330
         Index           =   1
         Left            =   2250
         TabIndex        =   84
         TabStop         =   0   'False
         Top             =   4215
         Width           =   375
      End
      Begin VB.CommandButton cmdFindOrg_503 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2280
         TabIndex        =   83
         TabStop         =   0   'False
         Top             =   3300
         Width           =   375
      End
      Begin VB.CommandButton cmdFindOrg_503 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2280
         TabIndex        =   82
         TabStop         =   0   'False
         Top             =   2850
         Width           =   375
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00C0FFFF&
         Caption         =   "แบ่งตาม"
         Height          =   960
         Left            =   180
         TabIndex        =   79
         Top             =   360
         Width           =   4545
         Begin VB.OptionButton OptType_503 
            BackColor       =   &H00C0FFFF&
            Caption         =   "รหัสประเภทเครื่องจักรกล"
            Height          =   315
            Index           =   1
            Left            =   2160
            TabIndex        =   81
            Top             =   405
            Width           =   2160
         End
         Begin VB.OptionButton OptType_503 
            BackColor       =   &H00C0FFFF&
            Caption         =   "หน่วยงาน"
            Height          =   315
            Index           =   0
            Left            =   585
            TabIndex        =   80
            Top             =   405
            Value           =   -1  'True
            Width           =   1260
         End
      End
      Begin EMS.SmartTextBox txtYear_503 
         Height          =   315
         Left            =   1575
         TabIndex        =   86
         Top             =   2460
         Width           =   645
         _extentx        =   1138
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":09B0
         textfont        =   "frmEMSR341.frx":09DC
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtEqTypeDesc_503 
         Height          =   315
         Index           =   0
         Left            =   2685
         TabIndex        =   87
         TabStop         =   0   'False
         Top             =   3780
         Width           =   2100
         _extentx        =   3704
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0A08
         textfont        =   "frmEMSR341.frx":0A34
      End
      Begin EMS.SmartTextBox txtEqType_503 
         Height          =   315
         Index           =   0
         Left            =   1575
         TabIndex        =   88
         Top             =   3780
         Width           =   615
         _extentx        =   1085
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0A60
         textfont        =   "frmEMSR341.frx":0A8C
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtEqTypeDesc_503 
         Height          =   315
         Index           =   1
         Left            =   2685
         TabIndex        =   89
         TabStop         =   0   'False
         Top             =   4245
         Width           =   2100
         _extentx        =   3704
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0AB8
         textfont        =   "frmEMSR341.frx":0AE4
      End
      Begin EMS.SmartTextBox txtEqType_503 
         Height          =   315
         Index           =   1
         Left            =   1575
         TabIndex        =   90
         Top             =   4215
         Width           =   615
         _extentx        =   1085
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0B10
         textfont        =   "frmEMSR341.frx":0B3C
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtOrgDesc_503 
         Height          =   315
         Index           =   1
         Left            =   2700
         TabIndex        =   91
         Top             =   3300
         Width           =   2085
         _extentx        =   3678
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   16777215
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0B68
         textfont        =   "frmEMSR341.frx":0B94
      End
      Begin EMS.SmartTextBox txtOrgDesc_503 
         Height          =   315
         Index           =   0
         Left            =   2700
         TabIndex        =   92
         Top             =   2850
         Width           =   2085
         _extentx        =   3678
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   16777215
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0BC0
         textfont        =   "frmEMSR341.frx":0BEC
      End
      Begin MSMask.MaskEdBox mskOrg_503 
         Height          =   285
         Index           =   0
         Left            =   1575
         TabIndex        =   93
         Top             =   2880
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg_503 
         Height          =   285
         Index           =   1
         Left            =   1575
         TabIndex        =   94
         Top             =   3300
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label22 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   225
         TabIndex        =   100
         Top             =   2490
         Width           =   1320
      End
      Begin VB.Label Label21 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
         Height          =   405
         Left            =   255
         TabIndex        =   99
         Top             =   3735
         Width           =   1290
      End
      Begin VB.Label Label20 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   285
         TabIndex        =   98
         Top             =   4260
         Width           =   1215
      End
      Begin VB.Label lblOrgFrom_503 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน  จาก"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   90
         TabIndex        =   97
         Top             =   2820
         Width           =   1440
      End
      Begin VB.Label Label18 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   600
         TabIndex        =   96
         Top             =   3345
         Width           =   915
      End
      Begin VB.Label Label14 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "จาก"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   90
         TabIndex        =   95
         Top             =   3030
         Width           =   1440
      End
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "502"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   6
      Left            =   645
      TabIndex        =   104
      Top             =   7170
      Width           =   4965
      Begin VB.CommandButton cmdFindOrg_502 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   2160
         TabIndex        =   106
         TabStop         =   0   'False
         Top             =   1800
         Width           =   375
      End
      Begin VB.CommandButton cmdFindOrg_502 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2160
         TabIndex        =   105
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin EMS.SmartTextBox txtOrgDesc_502 
         Height          =   315
         Index           =   1
         Left            =   2640
         TabIndex        =   107
         Top             =   1770
         Width           =   2085
         _extentx        =   3678
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0C18
         textfont        =   "frmEMSR341.frx":0C44
      End
      Begin EMS.SmartTextBox txtOrgDesc_502 
         Height          =   315
         Index           =   0
         Left            =   2640
         TabIndex        =   108
         Top             =   1245
         Width           =   2055
         _extentx        =   3625
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0C70
         textfont        =   "frmEMSR341.frx":0C9C
      End
      Begin EMS.SmartTextBox txtYear_502 
         Height          =   315
         Left            =   1440
         TabIndex        =   109
         Top             =   780
         Width           =   645
         _extentx        =   1138
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0CC8
         textfont        =   "frmEMSR341.frx":0CF4
         alignment       =   2
         alignment       =   2
      End
      Begin MSMask.MaskEdBox mskOrg_502 
         Height          =   285
         Index           =   0
         Left            =   1440
         TabIndex        =   110
         Top             =   1245
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrg_502 
         Height          =   285
         Index           =   1
         Left            =   1440
         TabIndex        =   111
         Top             =   1770
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin VB.Label Label24 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   150
         TabIndex        =   114
         Top             =   1815
         Width           =   1215
      End
      Begin VB.Label Label23 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "หน่วยงาน  จาก"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   120
         TabIndex        =   113
         Top             =   1245
         Width           =   1290
      End
      Begin VB.Label Label19 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   90
         TabIndex        =   112
         Top             =   810
         Width           =   1320
      End
   End
   Begin VB.Frame fraPrint 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   645
      Left            =   6300
      TabIndex        =   12
      Top             =   6435
      Width           =   5175
      Begin VB.CommandButton cmdEnd 
         Caption         =   "กลับเมนูก่อนหน้า"
         Height          =   375
         Left            =   3720
         TabIndex        =   5
         Top             =   120
         Width           =   1410
      End
      Begin VB.CommandButton CmdPrint 
         Caption         =   "ตัวอย่างก่อนพิมพ์"
         Height          =   375
         Left            =   1920
         TabIndex        =   4
         Top             =   120
         Width           =   1590
      End
   End
   Begin VB.Frame fraFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   645
      Left            =   195
      TabIndex        =   9
      Top             =   6435
      Width           =   6105
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1215
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   180
         Width           =   4065
         _extentx        =   7170
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   14737632
         disableforecolor=   0
         locked          =   -1
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0D20
         textfont        =   "frmEMSR341.frx":0D4C
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   135
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   225
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Enabled         =   0   'False
         Height          =   315
         Left            =   5370
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   165
         Width           =   375
      End
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Caption         =   "รายงาน"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6450
      Left            =   180
      TabIndex        =   6
      Top             =   0
      Width           =   11295
      Begin VB.Frame fraCaption 
         BackColor       =   &H00FFFFFF&
         Height          =   975
         Left            =   6180
         TabIndex        =   115
         Top             =   180
         Width           =   5025
         Begin VB.TextBox txtReportName 
            BorderStyle     =   0  'None
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   9.75
               Charset         =   222
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00DD5500&
            Height          =   735
            Left            =   120
            MultiLine       =   -1  'True
            TabIndex        =   116
            Text            =   "frmEMSR341.frx":0D78
            Top             =   180
            Width           =   4785
         End
      End
      Begin MSComctlLib.TreeView TreeReport 
         Height          =   6075
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   6015
         _ExtentX        =   10610
         _ExtentY        =   10716
         _Version        =   393217
         LabelEdit       =   1
         Style           =   7
         Appearance      =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประเภทออกรายงาน"
         Height          =   5175
         Left            =   6210
         TabIndex        =   7
         Top             =   1140
         Width           =   4995
      End
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame fraReport 
      BackColor       =   &H00C0FFFF&
      Caption         =   "501"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6165
      Index           =   0
      Left            =   45
      TabIndex        =   13
      Top             =   7170
      Width           =   4965
      Begin EMS.SmartTextBox txtYear_501 
         Height          =   315
         Left            =   1440
         TabIndex        =   1
         Top             =   780
         Width           =   645
         _extentx        =   1138
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   4
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0D85
         textfont        =   "frmEMSR341.frx":0DB1
         alignment       =   2
         alignment       =   2
      End
      Begin VB.CommandButton cmdEq_Type 
         Caption         =   "..."
         Height          =   330
         Index           =   0
         Left            =   2160
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   1245
         Width           =   375
      End
      Begin VB.CommandButton cmdEq_Type 
         Caption         =   "..."
         Height          =   330
         Index           =   1
         Left            =   2160
         TabIndex        =   14
         TabStop         =   0   'False
         Top             =   1770
         Width           =   375
      End
      Begin EMS.SmartTextBox txtDescEq_Type_501 
         Height          =   315
         Index           =   0
         Left            =   2640
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   1245
         Width           =   2235
         _extentx        =   3942
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0DDD
         textfont        =   "frmEMSR341.frx":0E09
      End
      Begin EMS.SmartTextBox txtEq_Type_501 
         Height          =   315
         Index           =   0
         Left            =   1440
         TabIndex        =   2
         Top             =   1245
         Width           =   660
         _extentx        =   1164
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0E35
         textfont        =   "frmEMSR341.frx":0E61
         alignment       =   2
         alignment       =   2
      End
      Begin EMS.SmartTextBox txtDescEq_Type_501 
         Height          =   315
         Index           =   1
         Left            =   2640
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   1800
         Width           =   2235
         _extentx        =   3942
         _extenty        =   556
         backcolor       =   14737632
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0E8D
         textfont        =   "frmEMSR341.frx":0EB9
      End
      Begin EMS.SmartTextBox txtEq_Type_501 
         Height          =   315
         Index           =   1
         Left            =   1440
         TabIndex        =   3
         Top             =   1770
         Width           =   660
         _extentx        =   1164
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disableforecolor=   0
         inputstyle      =   1
         maxlength       =   2
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         textfont        =   "frmEMSR341.frx":0EE5
         textfont        =   "frmEMSR341.frx":0F11
         alignment       =   2
         alignment       =   2
      End
      Begin VB.Label Label4 
         BackColor       =   &H00C0FFFF&
         Caption         =   "ประจำปีงบประมาณ "
         ForeColor       =   &H00FF0000&
         Height          =   255
         Left            =   90
         TabIndex        =   20
         Top             =   810
         Width           =   1320
      End
      Begin VB.Label Label9 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "รหัสประเภทเครื่อง จักรกลจาก"
         Height          =   405
         Left            =   120
         TabIndex        =   19
         Top             =   1200
         Width           =   1290
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00C0FFFF&
         Caption         =   "ถึง"
         Height          =   255
         Left            =   150
         TabIndex        =   18
         Top             =   1815
         Width           =   1215
      End
   End
End
Attribute VB_Name = "frmEMSR341"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS341"
Private Const SCREEN_ID = "EMSS341"
Private Const TITLE_NAME = "รายงาน"

Private Const CONST_FRA_REPORT_NAME_TOP = 150
Private Const CONST_FRA_REPORT_NAME_LEFT = 6180
Private Const CONST_FRA_REPORT_NAME_WIDTH = 5025
Private Const CONST_FRA_REPORT_NAME_HEIGHT = 975

Private Const CONST_FRA_MAIN_TOP = 0
Private Const CONST_FRA_MAIN_LEFT = 180
Private Const CONST_FRA_MAIN_WIDTH = 11295
Private Const CONST_FRA_MAIN_HEIGHT = 6450

Private Const CONST_TREE_TOP = 240
Private Const CONST_TREE_LEFT = 120
Private Const CONST_TREE_WIDTH = 6015
Private Const CONST_TREE_HEIGHT = 6075

Private Const CONST_FRA_CONDITION_TOP = 1140
Private Const CONST_FRA_CONDITION_LEFT = 6390
Private Const CONST_FRA_CONDITION_WIDTH = 4995
Private Const CONST_FRA_CONDITION_HEIGHT = 5175

Private Const CONST_FRA_FILE_TOP = 6435
Private Const CONST_FRA_FILE_LEFT = 195
Private Const CONST_FRA_FILE_WIDTH = 6105
Private Const CONST_FRA_FILE_HEIGHT = 645

Private Const CONST_FRA_PRINT_TOP = 6435
Private Const CONST_FRA_PRINT_LEFT = 6300
Private Const CONST_FRA_PRINT_WIDTH = 5175
Private Const CONST_FRA_PRINT_HEIGHT = 645

Private mClsReport As clsReport
Private Const FilterPic = "Text (*.txt)|*.txt"
Private COUNT_REP   As Long

Private mStrFlagForJob() As String





Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

If chkToFile.Value = CHK_TRUE Then
   cmdToFile.Enabled = True
   txtToFile.Text = gAppPathReport & TreeReport.SelectedItem.Key & ".txt"
Else
   cmdToFile.Enabled = False
   txtToFile.Text = ""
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





Private Sub cmdDate_302_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate_302(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_302_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEnd_Click()
On Error GoTo ErrHandle

    Unload Me
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEnd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ShowPopUpMachineType(txtTypeCode As SmartTextBox, txtDescType As SmartTextBox)
On Error GoTo ErrHandle

Dim Frm As frmEMSS814 'ค้นรหัสประเภท
Set Frm = New frmEMSS814
Frm.gCase = gConstCaseTYPE_MACHINE
Frm.gSCREEN_ID = "EMSS814"
Frm.gTITLE_NAME = "ค้นหารหัสประเภทเครื่องจักรกล"
Load Frm
If Frm.gLoadForm Then
   Frm.Show vbModal
   If Frm.gConfirm Then
      txtTypeCode.Text = Frm.gEQ_TYPE_CODE
      txtDescType.Text = Frm.gEQ_TYPE_NAME
   End If
End If
Unload Frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpMachineType")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpMachineType", gErrhandler.LastErrMsg
End Sub


Private Sub ShowPopUpOrg_Addresss(mskAd As MaskEdBox, txtDesc As SmartTextBox)
On Error GoTo ErrHandle
Dim Frm As frmEMSS815
Dim sOrgCode As String
Set Frm = New frmEMSS815

Frm.gService_Type = gUser.Org_Level
Frm.gService_Option = gOrgIntType.Internal
Frm.gWITH_IN_ORG_LOGIN = FLAG_N
Frm.gINCLUDE_SUB_ORG = FLAG_Y
Frm.gAMPHUR_LEVEL = FLAG_N
Frm.gCase = gConstCaseE8
Frm.gSTATUS = FLAG_Y
Frm.gSCREEN_ID = "EMSS815"
Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
Frm.Show vbModal
If Not Frm.SelectCancel Then
   sOrgCode = Frm.gOrg_Code
   sOrgCode = sOrgCode & "-" & Frm.gORG_SUBCODE
   mskAd.Text = sOrgCode
   mskAd.Tag = Frm.gOrg_ID
   txtDesc.Text = Frm.gOrg_Name
   mLock.UnlockUI
   If mskAd.Enabled Then mskAd.SetFocus
End If

Unload Frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ShowPopUpOrg_Addresss")
   err.Raise gErrhandler.LastErrNo, "ShowPopUpOrg_Addresss", gErrhandler.LastErrMsg
End Sub


Private Sub cmdEQ_Type_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpMachineType(txtEq_Type_501(Index), txtDescEq_Type_501(Index))
mLock.UnlockUI
If txtEq_Type_501(Index).Enabled Then txtEq_Type_501(Index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_Type806_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cmdEq_Type509_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpMachineType(txtEq_Type_509(Index), txtDescEq_Type_509(Index))
mLock.UnlockUI
If txtEq_Type_509(Index).Enabled Then txtEq_Type_509(Index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEq_Type509_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqType_503_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpMachineType(txtEqType_503(Index), txtEqTypeDesc_503(Index))
mLock.UnlockUI
If txtEqType_503(Index).Enabled Then txtEqType_503(Index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqType_503_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEqType_505_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpMachineType(txtEqType_505(Index), txtEqTypeDesc_505(Index))
mLock.UnlockUI
If txtEqType_505(Index).Enabled Then txtEqType_505(Index).SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEqType_505_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_302_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ShowPopUpOrg_Addresss(mskOrg_302, txtOrgDesc_302)
   mLock.UnlockUI
   If mskOrg_302.Enabled Then mskOrg_302.SetFocus


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_302_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_502_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskOrg_502(Index), txtOrgDesc_502(Index))
mLock.UnlockUI
If mskOrg_502(Index).Enabled Then mskOrg_502(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_502_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_503_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskOrg_503(Index), txtOrgDesc_503(Index))
mLock.UnlockUI
If mskOrg_503(Index).Enabled Then mskOrg_503(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_503_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_505_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskOrg_505(Index), txtOrgDesc_505(Index))
mLock.UnlockUI
If mskOrg_505(Index).Enabled Then mskOrg_505(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_505_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_507_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskOrg_507(Index), txtOrgDesc_507(Index))
mLock.UnlockUI
If mskOrg_507(Index).Enabled Then mskOrg_507(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_507_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFindOrg_510_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call ShowPopUpOrg_Addresss(mskOrg_510(Index), txtOrgDesc_510(Index))
mLock.UnlockUI
If mskOrg_510(Index).Enabled Then mskOrg_510(Index).SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFindOrg_510_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function SelectDOH() As Boolean
On Error GoTo ErrHandle

   SelectDOH = False

   Dim strNo As String

   frmEMSS_301.Show vbModal
   
   If frmEMSS_301.gConfirm Then
   
      strNo = Format_Machine(frmEMSS_301.gDOH_NO, False)
      If Len(strNo) = 8 Then
         If gCurrBudgetEquipType <> gBudgetEquipType.Gov_Code Then
            MsgBox GetMsg(Invalid_Data, "เครื่องจักรกล (" & gBudgetEquipType.Gov_Desc & ") ")
            GoTo BEFORE_EXIT
         End If
      ElseIf Len(strNo) = 9 Then
         If gCurrBudgetEquipType <> gBudgetEquipType.NonGov_Code Then
            MsgBox GetMsg(Invalid_Data, "เครื่องจักรกล (" & gBudgetEquipType.NonGov_Desc & ") ")
            GoTo BEFORE_EXIT
         End If
      End If
      
      mskMachineID_302.Text = frmEMSS_301.gDOH_NO

      
   End If
   Unload frmEMSS_301

   SelectDOH = True

BEFORE_EXIT:
   Unload frmEMSS_301
   Me.Enabled = True
   If mskMachineID_302.Enabled Then
      mskMachineID_302.SetFocus
   End If
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOH")
   err.Raise gErrhandler.LastErrNo, "SelectDOH", gErrhandler.LastErrMsg
End Function


Private Sub cmdMachineID_302_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not SelectDOH Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdMachineID_302_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectDOC() As Boolean
On Error GoTo ErrHandle

   frmEMSS333s.Show vbModal
   If frmEMSS333s.gConfirm Then
      txtP104_302.Text = frmEMSS333s.DOC_NO
   End If
   Unload frmEMSS333s

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectDOC")
   err.Raise gErrhandler.LastErrNo, "SelectDOC", gErrhandler.LastErrMsg
End Function

Private Sub cmdP104_302_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not SelectDOC Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdP104_302_Click")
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
Dim errcode As Long

   If Not Validate_Data Then GoTo BEFORE_EXIT
   Call AddParameter
   
'#############  Load Form Preview ################
   Load frmPreview
   Set mClsReport.VSPrinter = frmPreview.mSVSP
   If chkToFile.Value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

'############# Preview Report ################
   If Not mClsReport.Previews(errcode) Then GoTo BEFORE_EXIT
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
   Call gErrhandler.LogError(MODULE_NAME, "CmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub AddParameter()
On Error GoTo ErrHandle
Dim sDateTime As String

sDateTime = GetServerUserDate(True)

   Select Case TreeReport.SelectedItem.Key
      
         
      Case "EMSR302"
'         Set mClsReport = New clsRptEMSR302
'         Call mClsReport.AddParam(Trim$(mskOrg_302.Tag), "ORG_ID")
'         Call mClsReport.AddParam(Trim$(mskMachineID_302.Text), "DOH_NO")
'         Call mClsReport.AddParam(Trim$(mskDate_302(0).Text), "START_DOC_DATE")
'         Call mClsReport.AddParam(Trim$(mskDate_302(1).Text), "END_DOC_DATE")
'         Call mClsReport.AddParam(Trim$(txtP104_302.Text), "DOC_NO")
'         Call mClsReport.AddParam(mStrFlagForJob(cboJobType_302.ListIndex), "FLAG_FOR_JOB")
         
      Case "EMSR303"
      Case "EMSR304"
      Case "EMSR307"
      Case "EMSR308"
      Case "EMSR309"
      Case "EMSR310"
      Case "EMSR311"
      Case "EMSR312"
      Case "EMSR313"
         Set mClsReport = New clsRptEMSR313
         Call mClsReport.AddParam("9", "ORG_ID")
         
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam("530-00", "ORG_CODE_SCODE")
         Call mClsReport.AddParam("สำนักทางหลวงที่ 2 (แพร่)", "ORG_NAME")

      Case "EMSR314"
         
         
      Case "EMSR501"
      
         Set mClsReport = New clsRptEMSR501
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear_501.Text), "BUDGET_YEAR")
         Call mClsReport.AddParam(Trim$(txtEq_Type_501(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEq_Type_501(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtDescEq_Type_501(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtDescEq_Type_501(1).Text), "EQ_TYPE_NAME_TO")
         
      Case "EMSR502"
         Set mClsReport = New clsRptEMSR502
         
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear_502.Text), "BUDGET_YEAR")
       
         Call mClsReport.AddParam(Trim$(mskOrg_502(0).Text), "ORG_CODE_SCODE_FROM")
         Call mClsReport.AddParam(Trim$(mskOrg_502(1).Text), "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_502(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_502(1).Text), "ORG_NAME_TO")
         
      Case "EMSR503", "EMSR504"
         If TreeReport.SelectedItem.Key = "EMSR503" Then
         Set mClsReport = New clsRptEMSR503
         ElseIf TreeReport.SelectedItem.Key = "EMSR504" Then
         Set mClsReport = New clsRptEMSR504
         End If
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear_503.Text), "BUDGET_YEAR")
         Call mClsReport.AddParam(Trim$(txtEqType_503(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEqType_503(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc_503(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc_503(1).Text), "EQ_TYPE_NAME_TO")

         Call mClsReport.AddParam(Trim$(mskOrg_503(0).Text), "ORG_CODE_SCODE_FROM")
         Call mClsReport.AddParam(Trim$(mskOrg_503(1).Text), "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_503(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_503(1).Text), "ORG_NAME_TO")

         If OptType_503(0).Value Then
               Call mClsReport.AddParam("TYPE_ORG", "TYPE")
          Else
               Call mClsReport.AddParam("TYPE_EQ_TYPE_CODE", "TYPE")
         End If

         If OptRepair_503(0).Value Then
               Call mClsReport.AddParam("REPAIR_OWN", "REPAIR")
          Else
               Call mClsReport.AddParam("REPAIR_OTHER", "REPAIR")
         End If

         Case "EMSR505", "EMSR506"
         If TreeReport.SelectedItem.Key = "EMSR505" Then
         Set mClsReport = New clsRptEMSR505
         ElseIf TreeReport.SelectedItem.Key = "EMSR506" Then
         Set mClsReport = New clsRptEMSR506
         End If
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear_505.Text), "BUDGET_YEAR")
         Call mClsReport.AddParam(Trim$(txtEqType_505(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEqType_505(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc_505(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtEqTypeDesc_505(1).Text), "EQ_TYPE_NAME_TO")
         
         Call mClsReport.AddParam(Trim$(mskOrg_505(0).Text), "ORG_CODE_SCODE_FROM")
         Call mClsReport.AddParam(Trim$(mskOrg_505(1).Text), "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_505(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_505(1).Text), "ORG_NAME_TO")
   
         If OptType(0).Value Then
               Call mClsReport.AddParam("TYPE_ORG", "TYPE")
          Else
               Call mClsReport.AddParam("TYPE_EQ_TYPE_CODE", "TYPE")
         End If
         
         Case "EMSR507", "EMSR508"
         If TreeReport.SelectedItem.Key = "EMSR507" Then
         Set mClsReport = New clsRptEMSR507
         ElseIf TreeReport.SelectedItem.Key = "EMSR508" Then
         Set mClsReport = New ClsRptEMSR508
         End If
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear_507.Text), "BUDGET_YEAR")
       
         Call mClsReport.AddParam(Trim$(mskOrg_507(0).Text), "ORG_CODE_SCODE_FROM")
         Call mClsReport.AddParam(Trim$(mskOrg_507(1).Text), "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_507(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_507(1).Text), "ORG_NAME_TO")
         
         Case "EMSR509"
      
         Set mClsReport = New clsRptEMSR509
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear_509.Text), "BUDGET_YEAR")
         Call mClsReport.AddParam(Trim$(txtEq_Type_509(0).Text), "EQ_TYPE_CODE_FROM")
         Call mClsReport.AddParam(Trim$(txtEq_Type_509(1).Text), "EQ_TYPE_CODE_TO")
         Call mClsReport.AddParam(Trim$(txtDescEq_Type_509(0).Text), "EQ_TYPE_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtDescEq_Type_509(1).Text), "EQ_TYPE_NAME_TO")
         
         Case "EMSR510"
         Set mClsReport = New clsRptEMSR510
         
         Call mClsReport.AddParam(sDateTime, "DATETIME")
         Call mClsReport.AddParam(Trim$(txtYear_510.Text), "BUDGET_YEAR")
       
         Call mClsReport.AddParam(Trim$(mskOrg_510(0).Text), "ORG_CODE_SCODE_FROM")
         Call mClsReport.AddParam(Trim$(mskOrg_510(1).Text), "ORG_CODE_SCODE_TO")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_510(0).Text), "ORG_NAME_FROM")
         Call mClsReport.AddParam(Trim$(txtOrgDesc_510(1).Text), "ORG_NAME_TO")
         
   End Select



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddParameter")
   err.Raise gErrhandler.LastErrNo, "AddParameter", gErrhandler.LastErrMsg
End Sub


Private Function Validate_Data() As Boolean
On Error GoTo ErrHandle


Validate_Data = False

   Select Case TreeReport.SelectedItem.Key
      Case "EMSR301"
         
      Case "EMSR302"
         
      Case "EMSR501"
         If Not Validate_EMS501 Then GoTo BEFORE_EXIT
      Case "EMSR502"
         If Not Validate_EMS502 Then GoTo BEFORE_EXIT
      Case "EMSR503", "EMSR504"
         If Not Validate_EMS503_504 Then GoTo BEFORE_EXIT
      Case "EMSR505", "EMSR506"
         If Not Validate_EMS505_506 Then GoTo BEFORE_EXIT
      Case "EMSR507", "EMSR508"
         If Not Validate_EMS507_508 Then GoTo BEFORE_EXIT
      Case "EMSR509"
         If Not Validate_EMS509 Then GoTo BEFORE_EXIT
      Case "EMSR510"
         If Not Validate_EMS510 Then GoTo BEFORE_EXIT
   End Select

If chkToFile.Value Then
   If Trim$(txtToFile.Text) = "" Then
     Call MsgBox("กรุณาเลือกหรือสร้างชื่อ File ที่จะบันทึก", vbExclamation, MSG_TITLE_EXCLAMATION)
     If cmdToFile.Enabled Then cmdToFile.SetFocus
     GoTo BEFORE_EXIT
   End If
End If

Validate_Data = True


BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Data")
   err.Raise gErrhandler.LastErrNo, "Validate_Data", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMS510() As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String

Validate_EMS510 = False

   If Not Validate_Year(txtYear_510, True, "ประจำปีงบประมาณ") Then
      mLock.UnlockUI
      If txtYear_510.Enabled Then txtYear_510.SetFocus
      GoTo BEFORE_EXIT
   End If

''############################## รหัสหน่วยงาน ########################################
   If Trim$(mskOrg_510(0).Text) <> "___-__" Or Trim$(mskOrg_510(1).Text) <> "___-__" Then
         
         If Trim$(mskOrg_510(0).Text) <> "___-__" Then 'ถ้าตัวจากมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_510(0), txtOrgDesc_510(0), "รหัสหน่วยงานจาก", True) Then
               mLock.UnlockUI
               If mskOrg_510(0).Enabled Then mskOrg_510(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If Trim$(mskOrg_510(1).Text) <> "___-__" Then 'ถ้าตัวถึงมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_510(1), txtOrgDesc_510(1), "รหัสหน่วยงานถึง", True) Then
               mLock.UnlockUI
               If mskOrg_510(1).Enabled Then mskOrg_510(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีค่าและถึงไม่มีค่า ให้copy ค่าจากให้ค่าถึง
         If Trim$(mskOrg_510(0).Text) <> "___-__" And Trim$(mskOrg_510(1).Text) = "___-__" Then
            mskOrg_510(1).Text = mskOrg_510(0).Text
            txtOrgDesc_510(1).Text = txtOrgDesc_510(0).Text
         End If
         'ถ้าจากไม่มีค่าและถึงมีค่าให้ บอกให้กรอกจากด้วย
         If Trim$(mskOrg_510(0).Text) = "___-__" And Trim$(mskOrg_510(1).Text) <> "___-__" Then
            Call GetResMsg(0, "กรุณากรอกรหัสหน่วยงานจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_510(0).Enabled Then mskOrg_510(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง ให้บอกว่าข้อมูลไม่ถูกต้อง
         If val(Trim$(Replace(mskOrg_510(0).Text, "-", ""))) > val(Trim$(Replace(mskOrg_510(1).Text, "-", ""))) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสหน่วยงานจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_510(0).Enabled Then mskOrg_510(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
'      Else
'         'ถ้าไม่มีข้อมูลทั้งสองอันให้บอกว่า กรอกหน่วยงานด้วย
'         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "หน่วยงาน", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         If mskOrg_816(0).Enabled Then mskOrg_816(0).SetFocus
'         GoTo BEFORE_EXIT
      End If


Validate_EMS510 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS510")
   err.Raise gErrhandler.LastErrNo, "Validate_EMS510", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMS509() As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String

Validate_EMS509 = False

   If Not Validate_Year(txtYear_509, True, "ประจำปีงบประมาณ") Then
      mLock.UnlockUI
      If txtYear_509.Enabled Then txtYear_509.SetFocus
      GoTo BEFORE_EXIT
   End If

''############################## รหัสประเภทเครื่องจักรกล ########################################
   If Trim$(txtEq_Type_509(0).Text) = "" And Trim$(txtEq_Type_509(1).Text) = "" Then Validate_EMS509 = True: GoTo BEFORE_EXIT

   Index = 0   ' จาก
   If Index = 0 Then sMsg = "รหัสประเภทเครื่องจักรกลจาก" Else sMsg = "รหัสประเภทเครื่องจักรกลถึง"
   
   If Not Validate_EQ_Typecode(txtEq_Type_509(Index), txtDescEq_Type_509(Index), sMsg) Then
      mLock.UnlockUI
      If txtEq_Type_509(Index).Enabled Then txtEq_Type_509(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Index = 1  'ถึง
   If Index = 0 Then sMsg = "รหัสประเภทเครื่องจักรกลจาก" Else sMsg = "รหัสประเภทเครื่องจักรกลถึง"
   
   If Trim$(txtEq_Type_509(Index).Text) = "" Then
      txtEq_Type_509(Index).Text = txtEq_Type_509(0).Text   ' set  รหัสประเภทเครื่องจักรกล จาก ให้ ถึง
      txtDescEq_Type_509(Index).Text = txtDescEq_Type_509(0).Text
      GoTo STEP_OUT_EQ_TYPE
   End If
   
   If Not Validate_EQ_Typecode(txtEq_Type_509(Index), txtDescEq_Type_509(Index), sMsg) Then
      mLock.UnlockUI
      If txtEq_Type_509(Index).Enabled Then txtEq_Type_509(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
STEP_OUT_EQ_TYPE:
   
   If val(Replace(Replace(txtEq_Type_509(0).Text, "-", ""), "_", "")) > val(Replace(Replace(txtEq_Type_509(1).Text, "-", ""), "_", "")) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องรหัสประเภทเครื่องจักรกล จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEq_Type_509(0).Enabled Then txtEq_Type_509(0).SetFocus
      GoTo BEFORE_EXIT
   End If


Validate_EMS509 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS509")
   err.Raise gErrhandler.LastErrNo, "Validate_EMS509", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMS505_506() As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String

Validate_EMS505_506 = False

   If Not OptType(0).Value And Not OptType(1).Value Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "แบ่งตาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If OptType(0).Enabled Then OptType(0).SetFocus
      GoTo BEFORE_EXIT
   End If


   If Not Validate_Year(txtYear_505, True) Then
      mLock.UnlockUI
      If txtYear_505.Enabled Then txtYear_505.SetFocus
      GoTo BEFORE_EXIT
   End If
  
 'If OptType_806(0).Value Then

      ''############################## หน่วยงาน ########################################
     
      
      If Trim$(mskOrg_505(0).Text) <> "___-__" Or Trim$(mskOrg_505(1).Text) <> "___-__" Then
         
         If Trim$(mskOrg_505(0).Text) <> "___-__" Then 'ถ้าตัวจากมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_505(0), txtOrgDesc_505(0), "รหัสหน่วยงานจาก", True) Then
               mLock.UnlockUI
               If mskOrg_505(0).Enabled Then mskOrg_505(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If Trim$(mskOrg_505(1).Text) <> "___-__" Then 'ถ้าตัวถึงมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_505(1), txtOrgDesc_505(1), "รหัสหน่วยงานถึง", True) Then
               mLock.UnlockUI
               If mskOrg_505(1).Enabled Then mskOrg_505(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีค่าและถึงไม่มีค่า ให้copy ค่าจากให้ค่าถึง
         If Trim$(mskOrg_505(0).Text) <> "___-__" And Trim$(mskOrg_505(1).Text) = "___-__" Then
            mskOrg_505(1).Text = mskOrg_505(0).Text
            txtOrgDesc_505(1).Text = txtOrgDesc_505(0).Text
         End If
         'ถ้าจากไม่มีค่าและถึงมีค่าให้ บอกให้กรอกจากด้วย
         If Trim$(mskOrg_505(0).Text) = "___-__" And Trim$(mskOrg_505(1).Text) <> "___-__" Then
            Call GetResMsg(0, "กรุณากรอกรหัสหน่วยงานจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_505(0).Enabled Then mskOrg_505(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง ให้บอกว่าข้อมูลไม่ถูกต้อง
         If val(Trim$(Replace(mskOrg_505(0).Text, "-", ""))) > val(Trim$(Replace(mskOrg_505(1).Text, "-", ""))) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสหน่วยงานจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_505(0).Enabled Then mskOrg_505(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
'      Else
'         'ถ้าไม่มีข้อมูลทั้งสองอันให้บอกว่า กรอกหน่วยงานด้วย
'         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "หน่วยงาน", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         If mskOrg_816(0).Enabled Then mskOrg_816(0).SetFocus
'         GoTo BEFORE_EXIT
      End If

'ElseIf OptType_806(1).Value Then

''############################## รหัสประเภทเครื่องจักรกล ########################################

      Index = 0   ' จาก
      If Index = 0 Then sMsg = "รหัสประเภทเครื่องจักรกลจาก" Else sMsg = "รหัสประเภทเครื่องจักรกลถึง"
      
      If Trim$(txtEqType_505(0).Text) <> "" Or Trim$(txtEqType_505(1).Text) <> "" Then
      
         If Trim$(txtEqType_505(0).Text) <> "" Then 'ถ้าตัวจากมีข้อมูลให้ validate ก่อน
            If Not Validate_EQ_Typecode(txtEqType_505(0), txtEqTypeDesc_505(0), "รหัสประเภทเครื่องจักรกลจาก", True) Then
               mLock.UnlockUI
               If txtEqType_505(0).Enabled Then txtEqType_505(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         
         If Trim$(txtEqType_505(1).Text) <> "" Then 'ถ้าตัวถึงมีข้อมูลให้ validate ก่อน
            If Not Validate_EQ_Typecode(txtEqType_505(1), txtEqTypeDesc_505(1), "รหัสประเภทเครื่องจักรกลถึง", False) Then
               mLock.UnlockUI
               If txtEqType_505(1).Enabled Then txtEqType_505(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีข้อมูลถึงไม่มีข้อมูลให้ลอกจากให้ถึง
         If Trim$(txtEqType_505(0).Text) <> "" And Trim$(txtEqType_505(1).Text) = "" Then
            txtEqType_505(1).Text = txtEqType_505(0).Text
            txtEqTypeDesc_505(1).Text = txtEqTypeDesc_505(0).Text
         End If
         'ถ้าจากไม่มีข้อมูลถึงมีข้อมูล บอกให้กรอกจากด้วย
         If Trim$(txtEqType_505(0).Text) = "" And Trim$(txtEqType_505(1).Text) <> "" Then
            Call GetResMsg(0, "กรุณากรอกรหัสประเภทเครื่องจักรกลจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEqType_505(0).Enabled Then txtEqType_505(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง บอกว่าข้อมูลไม่ถูกต้อง
         If val(txtEqType_505(0).Text) > val(txtEqType_505(1).Text) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสประเภทเครื่องจักรกลจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEqType_505(0).Enabled Then txtEqType_505(0).SetFocus
            GoTo BEFORE_EXIT
         End If
'      Else
'         'ถ้าจากและถึงไม่มีข้อมูล บอกให้กรอกด้วย
'         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "รหัสประเภทเครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         If txtEq_816(0).Enabled Then txtEq_816(0).SetFocus
'         GoTo BEFORE_EXIT
      End If


'End If

Validate_EMS505_506 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS505_506")
   err.Raise gErrhandler.LastErrNo, "Validate_EMS505_506", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMS503_504() As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String

Validate_EMS503_504 = False

   If Not OptType_503(0).Value And Not OptType_503(1).Value Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "แบ่งตาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If OptType_503(0).Enabled Then OptType_503(0).SetFocus
      GoTo BEFORE_EXIT
   End If

If Not OptRepair_503(0).Value And Not OptRepair_503(1).Value Then
      Call GetResMsg(0, GetMsg(Reguire_OptionButton, "แบ่งตาม"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If OptRepair_503(0).Enabled Then OptRepair_503(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Year(txtYear_503, True) Then
      mLock.UnlockUI
      If txtYear_503.Enabled Then txtYear_503.SetFocus
      GoTo BEFORE_EXIT
   End If
  
 'If OptType_806(0).Value Then

      ''############################## หน่วยงาน ########################################
     
      
      If Trim$(mskOrg_503(0).Text) <> "___-__" Or Trim$(mskOrg_503(1).Text) <> "___-__" Then
         
         If Trim$(mskOrg_503(0).Text) <> "___-__" Then 'ถ้าตัวจากมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_503(0), txtOrgDesc_503(0), "รหัสหน่วยงานจาก", True) Then
               mLock.UnlockUI
               If mskOrg_503(0).Enabled Then mskOrg_503(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If Trim$(mskOrg_503(1).Text) <> "___-__" Then 'ถ้าตัวถึงมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_503(1), txtOrgDesc_503(1), "รหัสหน่วยงานถึง", True) Then
               mLock.UnlockUI
               If mskOrg_503(1).Enabled Then mskOrg_503(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีค่าและถึงไม่มีค่า ให้copy ค่าจากให้ค่าถึง
         If Trim$(mskOrg_503(0).Text) <> "___-__" And Trim$(mskOrg_503(1).Text) = "___-__" Then
            mskOrg_503(1).Text = mskOrg_503(0).Text
            txtOrgDesc_503(1).Text = txtOrgDesc_503(0).Text
         End If
         'ถ้าจากไม่มีค่าและถึงมีค่าให้ บอกให้กรอกจากด้วย
         If Trim$(mskOrg_503(0).Text) = "___-__" And Trim$(mskOrg_503(1).Text) <> "___-__" Then
            Call GetResMsg(0, "กรุณากรอกรหัสหน่วยงานจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_503(0).Enabled Then mskOrg_503(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง ให้บอกว่าข้อมูลไม่ถูกต้อง
         If val(Trim$(Replace(mskOrg_503(0).Text, "-", ""))) > val(Trim$(Replace(mskOrg_503(1).Text, "-", ""))) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสหน่วยงานจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_503(0).Enabled Then mskOrg_503(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
'      Else
'         'ถ้าไม่มีข้อมูลทั้งสองอันให้บอกว่า กรอกหน่วยงานด้วย
'         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "หน่วยงาน", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         If mskOrg_816(0).Enabled Then mskOrg_816(0).SetFocus
'         GoTo BEFORE_EXIT
      End If

'ElseIf OptType_806(1).Value Then

''############################## รหัสประเภทเครื่องจักรกล ########################################

      Index = 0   ' จาก
      If Index = 0 Then sMsg = "รหัสประเภทเครื่องจักรกลจาก" Else sMsg = "รหัสประเภทเครื่องจักรกลถึง"
      
      If Trim$(txtEqType_503(0).Text) <> "" Or Trim$(txtEqType_503(1).Text) <> "" Then
      
         If Trim$(txtEqType_503(0).Text) <> "" Then 'ถ้าตัวจากมีข้อมูลให้ validate ก่อน
            If Not Validate_EQ_Typecode(txtEqType_503(0), txtEqTypeDesc_503(0), "รหัสประเภทเครื่องจักรกลจาก", True) Then
               mLock.UnlockUI
               If txtEqType_503(0).Enabled Then txtEqType_503(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         
         If Trim$(txtEqType_503(1).Text) <> "" Then 'ถ้าตัวถึงมีข้อมูลให้ validate ก่อน
            If Not Validate_EQ_Typecode(txtEqType_503(1), txtEqTypeDesc_503(1), "รหัสประเภทเครื่องจักรกลถึง", False) Then
               mLock.UnlockUI
               If txtEqType_503(1).Enabled Then txtEqType_503(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีข้อมูลถึงไม่มีข้อมูลให้ลอกจากให้ถึง
         If Trim$(txtEqType_503(0).Text) <> "" And Trim$(txtEqType_503(1).Text) = "" Then
            txtEqType_503(1).Text = txtEqType_503(0).Text
            txtEqTypeDesc_503(1).Text = txtEqTypeDesc_503(0).Text
         End If
         'ถ้าจากไม่มีข้อมูลถึงมีข้อมูล บอกให้กรอกจากด้วย
         If Trim$(txtEqType_503(0).Text) = "" And Trim$(txtEqType_503(1).Text) <> "" Then
            Call GetResMsg(0, "กรุณากรอกรหัสประเภทเครื่องจักรกลจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEqType_503(0).Enabled Then txtEqType_503(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง บอกว่าข้อมูลไม่ถูกต้อง
         If val(txtEqType_503(0).Text) > val(txtEqType_503(1).Text) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสประเภทเครื่องจักรกลจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If txtEqType_503(0).Enabled Then txtEqType_503(0).SetFocus
            GoTo BEFORE_EXIT
         End If
'      Else
'         'ถ้าจากและถึงไม่มีข้อมูล บอกให้กรอกด้วย
'         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "รหัสประเภทเครื่องจักรกล", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         If txtEq_816(0).Enabled Then txtEq_816(0).SetFocus
'         GoTo BEFORE_EXIT
      End If


'End If

Validate_EMS503_504 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS503_504")
   err.Raise gErrhandler.LastErrNo, "Validate_EMS503_504", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMS507_508() As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String

Validate_EMS507_508 = False

   If Not Validate_Year(txtYear_507, True, "ประจำปีงบประมาณ") Then
      mLock.UnlockUI
      If txtYear_507.Enabled Then txtYear_507.SetFocus
      GoTo BEFORE_EXIT
   End If

''############################## รหัสหน่วยงาน ########################################
   If Trim$(mskOrg_507(0).Text) <> "___-__" Or Trim$(mskOrg_507(1).Text) <> "___-__" Then
         
         If Trim$(mskOrg_507(0).Text) <> "___-__" Then 'ถ้าตัวจากมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_507(0), txtOrgDesc_507(0), "รหัสหน่วยงานจาก", True) Then
               mLock.UnlockUI
               If mskOrg_507(0).Enabled Then mskOrg_507(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If Trim$(mskOrg_507(1).Text) <> "___-__" Then 'ถ้าตัวถึงมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_507(1), txtOrgDesc_507(1), "รหัสหน่วยงานถึง", True) Then
               mLock.UnlockUI
               If mskOrg_507(1).Enabled Then mskOrg_507(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีค่าและถึงไม่มีค่า ให้copy ค่าจากให้ค่าถึง
         If Trim$(mskOrg_507(0).Text) <> "___-__" And Trim$(mskOrg_507(1).Text) = "___-__" Then
            mskOrg_507(1).Text = mskOrg_507(0).Text
            txtOrgDesc_507(1).Text = txtOrgDesc_507(0).Text
         End If
         'ถ้าจากไม่มีค่าและถึงมีค่าให้ บอกให้กรอกจากด้วย
         If Trim$(mskOrg_507(0).Text) = "___-__" And Trim$(mskOrg_507(1).Text) <> "___-__" Then
            Call GetResMsg(0, "กรุณากรอกรหัสหน่วยงานจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_507(0).Enabled Then mskOrg_507(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง ให้บอกว่าข้อมูลไม่ถูกต้อง
         If val(Trim$(Replace(mskOrg_507(0).Text, "-", ""))) > val(Trim$(Replace(mskOrg_507(1).Text, "-", ""))) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสหน่วยงานจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_507(0).Enabled Then mskOrg_507(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
'      Else
'         'ถ้าไม่มีข้อมูลทั้งสองอันให้บอกว่า กรอกหน่วยงานด้วย
'         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "หน่วยงาน", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         If mskOrg_816(0).Enabled Then mskOrg_816(0).SetFocus
'         GoTo BEFORE_EXIT
      End If


Validate_EMS507_508 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS507_508")
   err.Raise gErrhandler.LastErrNo, "Validate_EMS507_508", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMS502() As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String

Validate_EMS502 = False

   If Not Validate_Year(txtYear_502, True, "ประจำปีงบประมาณ") Then
      mLock.UnlockUI
      If txtYear_502.Enabled Then txtYear_502.SetFocus
      GoTo BEFORE_EXIT
   End If

''############################## รหัสหน่วยงาน ########################################
   If Trim$(mskOrg_502(0).Text) <> "___-__" Or Trim$(mskOrg_502(1).Text) <> "___-__" Then
         
         If Trim$(mskOrg_502(0).Text) <> "___-__" Then 'ถ้าตัวจากมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_502(0), txtOrgDesc_502(0), "รหัสหน่วยงานจาก", True) Then
               mLock.UnlockUI
               If mskOrg_502(0).Enabled Then mskOrg_502(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         If Trim$(mskOrg_502(1).Text) <> "___-__" Then 'ถ้าตัวถึงมีค่าให้ validate ก่อน
            If Not Validate_OrgCode(mskOrg_502(1), txtOrgDesc_502(1), "รหัสหน่วยงานถึง", True) Then
               mLock.UnlockUI
               If mskOrg_502(1).Enabled Then mskOrg_502(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
         'ถ้าจากมีค่าและถึงไม่มีค่า ให้copy ค่าจากให้ค่าถึง
         If Trim$(mskOrg_502(0).Text) <> "___-__" And Trim$(mskOrg_502(1).Text) = "___-__" Then
            mskOrg_502(1).Text = mskOrg_502(0).Text
            txtOrgDesc_502(1).Text = txtOrgDesc_502(0).Text
         End If
         'ถ้าจากไม่มีค่าและถึงมีค่าให้ บอกให้กรอกจากด้วย
         If Trim$(mskOrg_502(0).Text) = "___-__" And Trim$(mskOrg_502(1).Text) <> "___-__" Then
            Call GetResMsg(0, "กรุณากรอกรหัสหน่วยงานจากด้วย", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_502(0).Enabled Then mskOrg_502(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         'ถ้าจากมากกว่าถึง ให้บอกว่าข้อมูลไม่ถูกต้อง
         If val(Trim$(Replace(mskOrg_502(0).Text, "-", ""))) > val(Trim$(Replace(mskOrg_502(1).Text, "-", ""))) Then
            Call GetResMsg(0, "ข้อมูลไม่ถูกต้อง รหัสหน่วยงานจากมากกว่าถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
            mLock.UnlockUI
            If mskOrg_502(0).Enabled Then mskOrg_502(0).SetFocus
            GoTo BEFORE_EXIT
         End If
         
'      Else
'         'ถ้าไม่มีข้อมูลทั้งสองอันให้บอกว่า กรอกหน่วยงานด้วย
'         Call GetResMsg(ERR_CODE_DATA_NOT_NULL, "หน่วยงาน", , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         If mskOrg_816(0).Enabled Then mskOrg_816(0).SetFocus
'         GoTo BEFORE_EXIT
      End If


Validate_EMS502 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS502")
   err.Raise gErrhandler.LastErrNo, "Validate_EMS510", gErrhandler.LastErrMsg
End Function
Private Function Validate_EMS501() As Boolean
On Error GoTo ErrHandle
Dim Index As Long
Dim sMsg As String
Dim sOrgCode As String, sOrgSubCode As String

Validate_EMS501 = False

   If Not Validate_Year(txtYear_501, True, "ประจำปีงบประมาณ") Then
      mLock.UnlockUI
      If txtYear_501.Enabled Then txtYear_501.SetFocus
      GoTo BEFORE_EXIT
   End If

''############################## รหัสประเภทเครื่องจักรกล ########################################
   If Trim$(txtEq_Type_501(0).Text) = "" And Trim$(txtEq_Type_501(1).Text) = "" Then Validate_EMS501 = True: GoTo BEFORE_EXIT

   Index = 0   ' จาก
   If Index = 0 Then sMsg = "รหัสประเภทเครื่องจักรกลจาก" Else sMsg = "รหัสประเภทเครื่องจักรกลถึง"
   
   If Not Validate_EQ_Typecode(txtEq_Type_501(Index), txtDescEq_Type_501(Index), sMsg) Then
      mLock.UnlockUI
      If txtEq_Type_501(Index).Enabled Then txtEq_Type_501(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Index = 1  'ถึง
   If Index = 0 Then sMsg = "รหัสประเภทเครื่องจักรกลจาก" Else sMsg = "รหัสประเภทเครื่องจักรกลถึง"
   
   If Trim$(txtEq_Type_501(Index).Text) = "" Then
      txtEq_Type_501(Index).Text = txtEq_Type_501(0).Text   ' set  รหัสประเภทเครื่องจักรกล จาก ให้ ถึง
      txtDescEq_Type_501(Index).Text = txtDescEq_Type_501(0).Text
      GoTo STEP_OUT_EQ_TYPE
   End If
   
   If Not Validate_EQ_Typecode(txtEq_Type_501(Index), txtDescEq_Type_501(Index), sMsg) Then
      mLock.UnlockUI
      If txtEq_Type_501(Index).Enabled Then txtEq_Type_501(Index).SetFocus
      GoTo BEFORE_EXIT
   End If
   
STEP_OUT_EQ_TYPE:
   
   If val(Replace(Replace(txtEq_Type_501(0).Text, "-", ""), "_", "")) > val(Replace(Replace(txtEq_Type_501(1).Text, "-", ""), "_", "")) Then
      Call GetResMsg(0, "ข้อมูลไม่ถูกต้องรหัสประเภทเครื่องจักรกล จาก มากกว่า ถึง", , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEq_Type_501(0).Enabled Then txtEq_Type_501(0).SetFocus
      GoTo BEFORE_EXIT
   End If


Validate_EMS501 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EMS501")
   err.Raise gErrhandler.LastErrNo, "Validate_EMS501", gErrhandler.LastErrMsg
End Function


Private Function Validate_OrgCode(MskOrg As MaskEdBox, txtDesc_Org As SmartTextBox, ByVal pCation As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim sOrgCode As String, sOrgSubCode As String

Validate_OrgCode = False

   If Not isRequire Then
     If MskOrg.Text = gConstOrgAddressFormat Then
         Validate_OrgCode = True
         GoTo BEFORE_EXIT
     End If
   End If
   
   If MskOrg.Text <> gConstOrgAddressFormat Then
      Call SplitOrg_Code(MskOrg.Text, sOrgCode, sOrgSubCode)
      MskOrg.Text = sOrgCode & "-" & sOrgSubCode
   End If
   
   If Not Validate_MskOrgAddress(MskOrg, True, pCation) Then
      mLock.UnlockUI
      If MskOrg.Enabled Then MskOrg.SetFocus
      GoTo BEFORE_EXIT
   Else
      If Not GetOrg_ID(MskOrg, pCation, txtDesc_Org) Then
         mLock.UnlockUI
         If MskOrg.Enabled Then MskOrg.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

Validate_OrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_Org_Address")
   err.Raise gErrhandler.LastErrNo, "Validate_Org_Address", gErrhandler.LastErrMsg
End Function

Private Function Validate_EQ_Typecode(txtEQ_TypeCode As SmartTextBox, txtDesc_EQ_TypeCode As SmartTextBox, ByVal pCation As String, Optional ByVal isRequire As Boolean = True) As Boolean
On Error GoTo ErrHandle

Validate_EQ_Typecode = False

If Not isRequire Then
   If Trim$(txtEQ_TypeCode.Text) = "" Then
      Validate_EQ_Typecode = True
      GoTo BEFORE_EXIT
   End If
End If

If Trim$(txtEQ_TypeCode.Text) = "" Then
   Call GetResMsg(0, GetMsg(Missing_Data, pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
Else
   If Not IsNumeric(txtEQ_TypeCode.Text) Then
        Call GetResMsg(0, GetMsg(Invalid_Data, pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT
   End If
End If

If Not Check_Type_machine(txtEQ_TypeCode, pCation) Then
   GoTo BEFORE_EXIT
Else
   If Not GetEQ_Type_Code(txtEQ_TypeCode, txtDesc_EQ_TypeCode, pCation) Then
      GoTo BEFORE_EXIT
   End If
End If

Validate_EQ_Typecode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_EQ_TypeCode")
   err.Raise gErrhandler.LastErrNo, "Validate_EQ_TypeCode", gErrhandler.LastErrMsg
End Function

Private Function Check_Type_machine(txtEqType As SmartTextBox, ByVal pCaption As String) As Boolean
On Error GoTo ErrHandle
Check_Type_machine = False
If Len(txtEqType.Text) <> 2 Then
   Call GetResMsg(0, GetMsg(Invalid_Data, pCaption, "[ตัวเลข 2 หลัก]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
End If
Check_Type_machine = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_Type_machine")
   err.Raise gErrhandler.LastErrNo, "Check_Type_machine", gErrhandler.LastErrMsg
End Function

Private Function GetEQ_Type_Code(txtEqType As SmartTextBox, txtDescEqType As SmartTextBox, ByVal pCation As String) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim sEQ_Type As String
Dim pData(1) As String
Dim mServiceName As String
GetEQ_Type_Code = False

sEQ_Type = Trim$(txtEqType.Text)

pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_Type) Then GoTo BEFORE_EXIT

mServiceName = "E1_GetEquipType"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDescEqType.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, vbNewLine & pCation), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME")
pData(1) = SASDGetValue(gSASc, rcode, "EQ_TYPE_NAME_EN")
txtDescEqType.Text = pData(0)

GetEQ_Type_Code = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetEQ_Type_Code")
   err.Raise gErrhandler.LastErrNo, "GetEQ_Type_Code", gErrhandler.LastErrMsg
End Function

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

Call SelectFile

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

Private Sub SelectFile()
On Error GoTo ErrHandle

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   txtToFile.Text = cmdDialog.FileName

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.cStatusBar1.FormNo = SCREENNO(MODULE_NAME)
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

Private Sub SETUI()
On Error GoTo ErrHandle
Dim i As Long

 COUNT_REP = fraReport.COUNT

 fraMain.Top = CONST_FRA_MAIN_TOP
 fraMain.Left = CONST_FRA_MAIN_LEFT
 fraMain.Width = CONST_FRA_MAIN_WIDTH
 fraMain.Height = CONST_FRA_MAIN_HEIGHT
 
  
 fraCaption.Top = CONST_FRA_REPORT_NAME_TOP
 fraCaption.Left = CONST_FRA_REPORT_NAME_LEFT
 fraCaption.Width = CONST_FRA_REPORT_NAME_WIDTH
 fraCaption.Height = CONST_FRA_REPORT_NAME_HEIGHT
 
 fraFile.Top = CONST_FRA_FILE_TOP
 fraFile.Left = CONST_FRA_FILE_LEFT
 fraFile.Width = CONST_FRA_FILE_WIDTH
 fraFile.Height = CONST_FRA_FILE_HEIGHT
 
 fraPrint.Top = CONST_FRA_PRINT_TOP
 fraPrint.Left = CONST_FRA_PRINT_LEFT
 fraPrint.Width = CONST_FRA_PRINT_WIDTH
 fraPrint.Height = CONST_FRA_PRINT_HEIGHT
 fraPrint.BorderStyle = 0
 
 TreeReport.Top = CONST_TREE_TOP
 TreeReport.Left = CONST_TREE_LEFT
 TreeReport.Width = CONST_TREE_WIDTH
 TreeReport.Height = CONST_TREE_HEIGHT

 For i = 0 To COUNT_REP - 1
   fraReport(i).Top = CONST_FRA_CONDITION_TOP
   fraReport(i).Left = CONST_FRA_CONDITION_LEFT
   fraReport(i).Width = CONST_FRA_CONDITION_WIDTH
   fraReport(i).Height = CONST_FRA_CONDITION_HEIGHT
   fraReport(i).Visible = False
 Next

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SETUI")
   err.Raise gErrhandler.LastErrNo, "SETUI", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Set mLock = New clsLockUI
Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call InitForm_Style(Me, True, True)
   Call SETUI
   Call LoadReport
   chkToFile.Enabled = False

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

Private Sub LoadReport()
On Error GoTo ErrHandle

   Dim i As Long
   
   For i = 0 To COUNT_REP - 1
      fraReport(i).Visible = False
   Next
   
   With TreeReport
      .Nodes.Clear
'      .Nodes.Add , tvwFirst, "EMSF4_0", "เอกสาร"
'      i = 1
'      .Nodes.Add "EMSF4_0", tvwChild, "EMSF301", i & ". S-2 แผนงานและผลการบริหารหล่อลื่นและการตรวจซ่อมเครื่องจักรกล"
'      i = i + 1
'      .Nodes.Add "EMSF4_0", tvwChild, "EMSF302", i & ". พ.1-04 ใบเบิก-จ่ายอะไหล่"
'      i = i + 1
'      .Nodes.Add "EMSF4_0", tvwChild, "EMSF303", i & ". พ.6-08 ใบสั่งการบริการหล่อลื่น"
'      i = i + 1
'      .Nodes.Add "EMSF4_0", tvwChild, "EMSF304", i & ". พ.6-07 รายงานการรับ-จ่ายน้ำมันหล่อลื่น"
'      i = i + 1
'      .Nodes.Add "EMSF4_0", tvwChild, "EMSF305", i & ". พ.1-03 ใบสั่งจ่ายน้ำมัน"
'      i = i + 1
'      .Nodes.Add "EMSF4_0", tvwChild, "EMSF306", i & ". พ.6-09 บัตรบริการเปลี่ยนถ่ายน้ำมัน"
'      i = i + 1
'      .Nodes.Add "EMSF4_0", tvwChild, "EMSF307", i & ". SD-1,2,3 ตารางการบำรุงรักษาและบริการหล่อลื่น"
      i = 1
      .Nodes.Add , tvwFirst, "EMSR4_0", "รายงาน"
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR302", i & ". รายงานสรุปใบเบิก-จ่ายอะไหล่"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR303", i & ". รายงานสรุปใบสั่งการบริการหล่อลื่น"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR304", i & ". รายงานสรุปค่าน้ำมันหล่อลื่น"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR307", i & ". รายงานเครื่องจักรกลที่ครบกำหนดบำรุงรักษาและบริการหล่อลื่น"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR308", i & ". รายงานประวัติการบริการหล่อลื่น/ซ่อมบำรุง/ซ่อมใหญ่รายเครื่องจักรกล"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR309", i & ". รายงานแสดงเครื่องจักรกล/ยานพาหนะที่เข้ารับบริการ"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR310", i & ". รายงานแสดงจำนวนเครื่องจักรกล/ยานพาหนะที่เข้ารับบริการหล่อลื่น"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR311", i & ". รายงานแสดงจำนวนครั้งที่รับบริการหล่อลื่นของเครื่องจักรกล"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR312", i & ". รายงานเครื่องจักรกลที่ไม่ได้เข้ารับบริการ เนื่องจากมีอุปสรรค"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR313", i & ". รายงานแสดงข้อมูลพนักงานในหน่วยงาน"
      i = i + 1
      .Nodes.Add "EMSR4_0", tvwChild, "EMSR314", i & ". รายงานแสดงมิเตอร์สะสมรายเครื่องจักรกล"
'      .Nodes("EMSF4_0").Expanded = True
      .Nodes("EMSR4_0").Expanded = True
      
      'แบบฟอร์ม และ รายงาน ของ E5 ระบบ ซ่อมใหญ่
'      .Nodes.Add , tvwFirst, "EMSF5_0", "เอกสาร ระบบซ่อมใหญ่"
'      i = 1
'      .Nodes.Add "EMSF5_0", tvwChild, "EMSF501", i & ". แผนขอซ่อมใหญ่เครื่องจักรกลและยานพาหนะ S-4(แผน)"
'      i = i + 1
'      .Nodes.Add "EMSF5_0", tvwChild, "EMSF502", i & ". รายละเอียดประกอบแผนซ่อมใหญ่เครื่องจักรกล/ยานพาหนะ"
'      i = i + 1
'      .Nodes.Add "EMSF5_0", tvwChild, "EMSF503", i & ". แผนซ่อมใหญ่เครื่องจักรกลและยานพาหนะ ที่ได้รับการอนุมัติ"
'      i = i + 1
'      .Nodes.Add "EMSF5_0", tvwChild, "EMSF504", i & ". ผลซ่อมใหญ่เครื่องจักรกลและยานพาหนะ S-4(ผล)"
      i = 1
      .Nodes.Add , tvwFirst, "EMSR5_0", "รายงาน ระบบซ่อมใหญ่"
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR501", i & ". รายงานสรุปแผนขอซ่อมใหญ่เครื่องจักรและยานพาหนะ แยกตามรหัสประเภทเครื่องจักรกล"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR502", i & ". รายงานสรุปแผนขอซ่อมใหญ่เครื่องจักรกลและยานพาหนะ แยกตามศูนย์เครื่องจักรกลต้นสังกัด"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR503", i & ".  รายงานสรุปแผนการซ่อมใหญ่ที่ได้รับการอนุมัติ แยกตามศูนย์เครื่องจักรกลผู้ทำแผน"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR504", i & ".  รายงานสรุปแผนการซ่อมใหญที่ได้รับการอนุมัติ แยกตามศูนย์เครื่องจักรกลที่ซ่อม"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR505", i & ".  รายงานสรุปความคืบหน้าการซ่อมใหญ่ แยกตามศูนย์เครื่องจักรกลผู้ทำแผน"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR506", i & ".  รายงานสรุปความคืบหน้าการซ่อมใหญ่ แยกตามศูนย์เครื่องจักรกลที่ซ่อม"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR507", i & ".  รายงานสรุปจำนวนความคืบหน้าการซ่อมใหญ่ แยกตามศูนย์เครื่องจักรกลผู้ทำแผน"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR508", i & ". รายงานสรุปจำนวนความคืบหน้าการซ่อมใหญ่ แยกตามศูนย์เครื่องจักรกลที่ซ่อม"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR509", i & ". รายงานสรุปจำนวนนเงินตามแผนซ่อมใหญ่เครื่องจักรกลและยานพาหนะ แยกตามรหัสเครื่องจักร"
      i = i + 1
      .Nodes.Add "EMSR5_0", tvwChild, "EMSR510", i & ". รายงานสรุปจำนวนนเงินตามแผนซ่อมใหญ่เครื่องจักรกลและยานพาหนะ แยกตามศูนย์เครื่องจักรกลต้นสังกัด"
'      .Nodes("EMSF5_0").Expanded = True
      .Nodes("EMSR5_0").Expanded = True
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadReport")
   err.Raise gErrhandler.LastErrNo, "LoadReport", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

If Not mLock Is Nothing Then Set mLock = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = mID$(pData, 1, 3)
sOrgSubCode = mID$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, txtDesc As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_Code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_Code, sOrgSubCode)
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_Code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDesc.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSASc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSASc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSASc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSASc, rcode, "PRV_ID")
pData(6) = SASDGetValue(gSASc, rcode, "ADDR1")
pData(7) = SASDGetValue(gSASc, rcode, "ADDR2")
pData(8) = SASDGetValue(gSASc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSASc, rcode, "STATUS")
pData(10) = SASDGetValue(gSASc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_Code & "-" & sOrgSubCode
mskAd.Tag = Trim$(pData(0))
txtDesc.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function









Private Sub mskOrg_502_Change(Index As Integer)
On Error GoTo ErrHandle

txtOrgDesc_502(Index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_502_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_502_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrg_502(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_502_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_502_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sMsg As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

If Index = 0 Then
   sMsg = "หน่วยงานจาก"
Else
   sMsg = "หน่วยงานถึง"
End If

If KeyCode = vbKeyReturn Then
   If mskOrg_502(Index).Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(mskOrg_502(Index), sMsg, txtOrgDesc_502(Index)) Then GoTo BEFORE_EXIT
   End If
End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_502_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_503_Change(Index As Integer)
On Error GoTo ErrHandle

txtOrgDesc_503(Index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_503_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_503_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrg_503(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_503_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_503_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sMsg As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

If Index = 0 Then
   sMsg = "หน่วยงานจาก"
Else
   sMsg = "หน่วยงานถึง"
End If

If KeyCode = vbKeyReturn Then
   If mskOrg_503(Index).Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(mskOrg_503(Index), sMsg, txtOrgDesc_503(Index)) Then GoTo BEFORE_EXIT
   End If
End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_503_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_505_Change(Index As Integer)
On Error GoTo ErrHandle

txtOrgDesc_505(Index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_505_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_505_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrg_505(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_505_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_505_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sMsg As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

If Index = 0 Then
   sMsg = "หน่วยงานจาก"
Else
   sMsg = "หน่วยงานถึง"
End If

If KeyCode = vbKeyReturn Then
   If mskOrg_505(Index).Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(mskOrg_505(Index), sMsg, txtOrgDesc_505(Index)) Then GoTo BEFORE_EXIT
   End If
End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_505_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_507_Change(Index As Integer)
On Error GoTo ErrHandle

txtOrgDesc_507(Index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_507_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_507_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrg_507(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_507_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_507_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sMsg As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

If Index = 0 Then
   sMsg = "หน่วยงานจาก"
Else
   sMsg = "หน่วยงานถึง"
End If

If KeyCode = vbKeyReturn Then
   If mskOrg_507(Index).Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(mskOrg_507(Index), sMsg, txtOrgDesc_507(Index)) Then GoTo BEFORE_EXIT
   End If
End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_507_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_510_Change(Index As Integer)
On Error GoTo ErrHandle

txtOrgDesc_510(Index).Text = ""


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_510_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_510_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightMaskEdBox(mskOrg_510(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_510_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_510_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sMsg As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

If Index = 0 Then
   sMsg = "หน่วยงานจาก"
Else
   sMsg = "หน่วยงานถึง"
End If

If KeyCode = vbKeyReturn Then
   If mskOrg_510(Index).Text <> gConstOrgAddressFormat Then
      If Not GetOrg_ID(mskOrg_510(Index), sMsg, txtOrgDesc_510(Index)) Then GoTo BEFORE_EXIT
   End If
End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_510_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OptRepair_503_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "OptRepair_503_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OptType_503_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "OptType_503_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub OptType_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "OptType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub treeReport_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

       Call TreeReportClick
       
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "treeReport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub TreeReportClick()
On Error GoTo ErrHandle
Dim i As Integer
Dim ReportName As String


   'ซ่อน
   fraCondition.Visible = False
   For i = 0 To COUNT_REP - 1
      fraReport(i).Top = CONST_FRA_CONDITION_TOP
      fraReport(i).Visible = False
      fraReport(i).Caption = "เงื่อนไขในการออกรายงาน"
   Next
  
   Call ClearInput
   
   If mID$(TreeReport.SelectedItem.Key, 1, 3) = "EMS" Then
      ReportName = TreeReport.Nodes.Item(TreeReport.SelectedItem.Index).Text & "(" & TreeReport.SelectedItem.Key & ")"
   Else
      ReportName = TreeReport.Nodes.Item(TreeReport.SelectedItem.Index).Text
   End If
   txtReportName.Text = ReportName
  
  
  
   chkToFile.Enabled = True
   chkToFile.Value = CHK_FALSE
   txtToFile.Text = ""
   
   'Set Screen Report
   Select Case TreeReport.SelectedItem.Key
    
         
      Case "EMSR302"
         fraReport(7).Visible = True
         
         Call InitMaskMachine(mskMachineID_302)
         cmdDate_302(0).Picture = LoadResPicture("CALENDAR", 0)
         cmdDate_302(1).Picture = LoadResPicture("CALENDAR", 0)
         
         Call InitCombo_FlagForJob(cboJobType_302, mStrFlagForJob)
         cboJobType_302.ListIndex = 0

         mLock.UnlockUI
         mskOrg_302.SetFocus
         
      Case "EMSR303"
      Case "EMSR304"
      Case "EMSR307"
      Case "EMSR308"
      Case "EMSR309"
      Case "EMSR310"
      Case "EMSR311"
      Case "EMSR312"
      Case "EMSR313"
      Case "EMSR314"
         
      Case "EMSR501"
         fraReport(0).Visible = True
         mLock.UnlockUI
         txtYear_501.SetFocus
      Case "EMSR502"
         fraReport(6).Visible = True
         mLock.UnlockUI
         txtYear_502.SetFocus
      Case "EMSR503", "EMSR504"
         fraReport(5).Visible = True
         If TreeReport.SelectedItem.Key = "EMSR503" Then
            lblOrgFrom_503.Caption = "หน่วยงานผู้ทำแผน"
         ElseIf TreeReport.SelectedItem.Key = "EMSR504" Then
            lblOrgFrom_503.Caption = "หน่วยงานที่ซ่อมใหญ่"
         End If
         txtYear_503.TabIndex = 0: mskOrg_503(0).TabIndex = 1: mskOrg_503(1).TabIndex = 2
          txtEqType_503(0).TabIndex = 3: txtEqType_503(1).TabIndex = 4
          mLock.UnlockUI
          txtYear_503.SetFocus
          
         
      Case "EMSR505", "EMSR506"
         fraReport(1).Visible = True
         If TreeReport.SelectedItem.Key = "EMSR505" Then
            lblOrgFrom.Caption = "หน่วยงานผู้ทำแผน"
         ElseIf TreeReport.SelectedItem.Key = "EMSR506" Then
            lblOrgFrom.Caption = "หน่วยงานที่ซ่อมใหญ่"
         End If
         txtYear_505.TabIndex = 0: mskOrg_505(0).TabIndex = 1: mskOrg_505(1).TabIndex = 2
          txtEqType_505(0).TabIndex = 3: txtEqType_505(1).TabIndex = 4
          mLock.UnlockUI
          txtYear_505.SetFocus
          
      Case "EMSR507", "EMSR508"
         fraReport(2).Visible = True
         If TreeReport.SelectedItem.Key = "EMSR507" Then
            lblOrgFrom_507.Caption = "หน่วยงานผู้ทำแผน"
         ElseIf TreeReport.SelectedItem.Key = "EMSR508" Then
            lblOrgFrom_507.Caption = "หน่วยงานที่ซ่อมใหญ่"
         End If
         txtYear_507.TabIndex = 0: mskOrg_507(0).TabIndex = 1: mskOrg_507(1).TabIndex = 2
          mLock.UnlockUI
          txtYear_507.SetFocus
          
       Case "EMSR509"
         fraReport(3).Visible = True
         txtYear_509.TabIndex = 0: txtEq_Type_509(0).TabIndex = 1: txtEq_Type_509(1).TabIndex = 2
          mLock.UnlockUI
          txtYear_509.SetFocus
          
      Case "EMSR510"
         fraReport(4).Visible = True
         txtYear_510.TabIndex = 0: mskOrg_510(0).TabIndex = 1: mskOrg_510(1).TabIndex = 2
          mLock.UnlockUI
          txtYear_510.SetFocus
          
      Case Else
         chkToFile.Enabled = False
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "TreeReportClick")
   err.Raise gErrhandler.LastErrNo, "TreeReportClick", gErrhandler.LastErrMsg
End Sub

Private Sub ClearInput()
On Error GoTo ErrHandle

   txtReportName.Text = ""
 
   If TreeReport.SelectedItem.Key <> "EMSR505" Then
         txtYear_505.Text = ""
         mskOrg_505(0).Text = "___-__"
         mskOrg_505(1).Text = "___-__"
         txtEqType_505(0).Text = ""
         txtEqType_505(1).Text = ""
   End If
   If TreeReport.SelectedItem.Key <> "EMSR506" Then
         txtYear_505.Text = ""
         mskOrg_505(0).Text = "___-__"
         mskOrg_505(1).Text = "___-__"
         txtEqType_505(0).Text = ""
         txtEqType_505(1).Text = ""
   End If
'   If TreeReport.SelectedItem.Key <> "EMSR802" Then
'         txtYear.Text = ""
'         MskAddressOwner(0).Text = "___-__"
'         MskAddressOwner(1).Text = "___-__"
'         txtEq_Type(0).Text = ""
'         txtEq_Type(1).Text = ""
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR803" Then
'         txtYear_803.Text = ""
'         txtSequnce.Text = ""
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR804" Then
'         txtYear_803.Text = ""
'         txtSequnce.Text = ""
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR805" Then
'         txtYear_803.Text = ""
'         txtSequnce.Text = ""
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR806" Then
'         txtSeq_806.Text = ""
'         txtYear_806.Text = ""
'         MskAddressOwner_806(0).Tag = ""
'         MskAddressOwner_806(1).Tag = ""
'         MskAddressOwner_806(0).Text = "___-__"
'         MskAddressOwner_806(1).Text = "___-__"
'         txtDescAddressOwner_806(0).Text = ""
'         txtDescAddressOwner_806(1).Text = ""
'         txtEq_Type806(0).Text = ""
'         txtEq_Type806(1).Text = ""
'         txtDescEq_Type806(0).Text = ""
'         txtDescEq_Type806(1).Text = ""
'         OptType_806(0).Value = True
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR807" Then
'         txtSeq_806.Text = ""
'         txtYear_806.Text = ""
'         MskAddressOwner_806(0).Tag = ""
'         MskAddressOwner_806(1).Tag = ""
'         MskAddressOwner_806(0).Text = "___-__"
'         MskAddressOwner_806(1).Text = "___-__"
'         txtDescAddressOwner_806(0).Text = ""
'         txtDescAddressOwner_806(1).Text = ""
'         txtEq_Type806(0).Text = ""
'         txtEq_Type806(1).Text = ""
'         txtDescEq_Type806(0).Text = ""
'         txtDescEq_Type806(1).Text = ""
'         OptType_806(0).Value = True
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR808" Then
'         txtSeq_806.Text = ""
'         txtYear_806.Text = ""
'         MskAddressOwner_806(0).Tag = ""
'         MskAddressOwner_806(1).Tag = ""
'         MskAddressOwner_806(0).Text = "___-__"
'         MskAddressOwner_806(1).Text = "___-__"
'         txtDescAddressOwner_806(0).Text = ""
'         txtDescAddressOwner_806(1).Text = ""
'         txtEq_Type806(0).Text = ""
'         txtEq_Type806(1).Text = ""
'         txtDescEq_Type806(0).Text = ""
'         txtDescEq_Type806(1).Text = ""
'         OptType_806(0).Value = True
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR809" Then
'         txtYear_809.Text = ""
'         txtSeq_809.Text = ""
'         mskDate.Text = "__/__/____"
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR810" Then
'         txtYear_809.Text = ""
'         txtSeq_809.Text = ""
'         mskDate.Text = "__/__/____"
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR811" Then
'         txtYear_809.Text = ""
'         txtSeq_809.Text = ""
'         mskDate.Text = "__/__/____"
'   End If
'
'
'   If TreeReport.SelectedItem.Key <> "EMSR812" Then
'         txtSeq_812.Text = ""
'         txtYear_812.Text = ""
'         txtEq_Type812(0).Text = ""
'         txtEq_Type812(1).Text = ""
'         txtDescEq_Type812(0).Text = ""
'         txtDescEq_Type812(1).Text = ""
'         mskDate_812.Text = "__/__/____"
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR813" Then
'         txtSeq_812.Text = ""
'         txtYear_812.Text = ""
'         txtEq_Type812(0).Text = ""
'         txtEq_Type812(1).Text = ""
'         txtDescEq_Type812(0).Text = ""
'         txtDescEq_Type812(1).Text = ""
'         mskDate_812.Text = "__/__/____"
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR814" Then
'         txtSeq_812.Text = ""
'         txtYear_812.Text = ""
'         txtEq_Type812(0).Text = ""
'         txtEq_Type812(1).Text = ""
'         txtDescEq_Type812(0).Text = ""
'         txtDescEq_Type812(1).Text = ""
'         mskDate_812.Text = "__/__/____"
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR815" Then
'         txtYear_815.Text = ""
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR816" Then
'         txtYear_816.Text = ""
'         txtSeq_816.Text = ""
'         mskOrg_816(0).Text = "___-__"
'         mskOrg_816(1).Text = "___-__"
'         txtOrgDesc_816(0).Text = ""
'         txtOrgDesc_816(1).Text = ""
'         txtEq_816(0).Text = ""
'         txtEq_816(1).Text = ""
'         txtEqDesc_816(0).Text = ""
'         txtEqDesc_816(1).Text = ""
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR817" Then
'         txtYear_816.Text = ""
'         txtSeq_816.Text = ""
'         mskOrg_816(0).Text = "___-__"
'         mskOrg_816(1).Text = "___-__"
'         txtOrgDesc_816(0).Text = ""
'         txtOrgDesc_816(1).Text = ""
'         txtEq_816(0).Text = ""
'         txtEq_816(1).Text = ""
'         txtEqDesc_816(0).Text = ""
'         txtEqDesc_816(1).Text = ""
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR818" Then
'         txtYear_818.Text = ""
'         MskAddressOwner_818(0).Text = "___-__"
'         MskAddressOwner_818(1).Text = "___-__"
'   End If
'
'   If TreeReport.SelectedItem.Key <> "EMSR819" Then
'         txtyear_819.Text = ""
'         txtSeq_819.Text = ""
'         mskOrg_819(0).Text = "___-__"
'         mskOrg_819(1).Text = "___-__"
'         txtOrgDesc_819(0).Text = ""
'         txtOrgDesc_819(1).Text = ""
'         txtEq_819(0).Text = ""
'         txtEq_819(1).Text = ""
'         txtEqDesc_819(0).Text = ""
'         txtEqDesc_819(1).Text = ""
'
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR820" Then
'         txtyear_819.Text = ""
'         txtSeq_819.Text = ""
'         mskOrg_819(0).Text = "___-__"
'         mskOrg_819(1).Text = "___-__"
'         txtOrgDesc_819(0).Text = ""
'         txtOrgDesc_819(1).Text = ""
'         mskOrg_819(0).Text = "___-__"
'         mskOrg_819(1).Text = "___-__"
'         txtEq_819(0).Text = ""
'         txtEq_819(1).Text = ""
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR821" Then
'         mskDate_821(0).Text = "__/__/____"
'         mskDate_821(1).Text = "__/__/____"
'         mskOrg_821(0).Text = "___-__"
'         mskOrg_821(1).Text = "___-__"
'         txtOrgDesc_821(0).Text = ""
'         txtOrgDesc_821(1).Text = ""
'         txtEq_821(0).Text = ""
'         txtEq_821(1).Text = ""
'         txtEqDesc_821(0).Text = ""
'         txtEqDesc_821(1).Text = ""
'   End If
'   If TreeReport.SelectedItem.Key <> "EMSR822" Then
'         mskDate_821(0).Text = "__/__/____"
'         mskDate_821(1).Text = "__/__/____"
'         mskOrg_821(0).Text = "___-__"
'         mskOrg_821(1).Text = "___-__"
'         txtOrgDesc_821(0).Text = ""
'         txtOrgDesc_821(1).Text = ""
'         txtEq_821(0).Text = ""
'         txtEq_821(1).Text = ""
'         txtEqDesc_821(0).Text = ""
'         txtEqDesc_821(1).Text = ""
'   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearInput")
   err.Raise gErrhandler.LastErrNo, "ClearInput", gErrhandler.LastErrMsg
End Sub

Private Sub txtEq_Type_501_Change(Index As Integer)
On Error GoTo ErrHandle

txtDescEq_Type_501(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type_501_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type_501_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtEq_Type_501(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type_501_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type_509_Change(Index As Integer)
On Error GoTo ErrHandle

txtDescEq_Type_509(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type_509_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEq_Type_509_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtEq_Type_509(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEq_Type_509_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_503_Change(Index As Integer)
On Error GoTo ErrHandle

txtEqTypeDesc_503(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_503_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_503_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtEqType_503(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_503_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_503_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sMsgCaption As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

If Index = 0 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลจาก"
ElseIf Index = 1 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtEqType_503(Index).Text) <> "" Then
      If Not Check_Type_machine(txtEqType_503(Index), sMsgCaption) Then GoTo BEFORE_EXIT
      If Not GetEQ_Type_Code(txtEqType_503(Index), txtEqTypeDesc_503(Index), sMsgCaption) Then GoTo BEFORE_EXIT
   End If
End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_503_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_505_Change(Index As Integer)
On Error GoTo ErrHandle

txtEqTypeDesc_505(Index).Text = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_505_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_505_GotFocus(Index As Integer)
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtEqType_505(Index))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_505_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtEqType_505_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim sMsgCaption As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

If Index = 0 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลจาก"
ElseIf Index = 1 Then
  sMsgCaption = "รหัสประเภทเครื่องจักรกลถึง"
End If

If KeyCode = vbKeyReturn Then
   If Trim$(txtEqType_505(Index).Text) <> "" Then
      If Not Check_Type_machine(txtEqType_505(Index), sMsgCaption) Then GoTo BEFORE_EXIT
      If Not GetEQ_Type_Code(txtEqType_505(Index), txtEqTypeDesc_505(Index), sMsgCaption) Then GoTo BEFORE_EXIT
   End If
End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEqType_505_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_501_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_501)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_501_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_502_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_502)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_502_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_503_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_503)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_503_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_505_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_505)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_505_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_507_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_507)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_507_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_509_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_509)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_509_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_510_GotFocus()
On Error GoTo ErrHandle

Call SetHighLightTextBox(txtYear_510)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_510_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
