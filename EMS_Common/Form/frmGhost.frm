VERSION 5.00
Object = "{D2A89466-FC7D-4131-B447-ADBFB8A218C5}#77.4#0"; "SASc5CLI.ocx"
Object = "{0357D97A-FA53-484E-8B28-3B1BDAD37129}#5.2#0"; "SMTISC5.ocx"
Object = "{B750E518-2B33-43CE-ACFC-35C4A52CD9EE}#3.0#0"; "DTMClient.ocx"
Object = "{ECBB8835-E5F8-4390-8050-FEE2F1C6CB85}#1.0#0"; "SNC35.dll"
Begin VB.Form frmGhost 
   Caption         =   "Form1"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin SASc5CLI.SASc_5 SASc_51 
      Left            =   1380
      Top             =   1620
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin DTMClient.DTMC DTMC1 
      Left            =   3330
      Top             =   690
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin SMTISC5.SmarTISc SmarTISc1 
      Height          =   480
      Left            =   1260
      TabIndex        =   0
      Top             =   660
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
   End
   Begin SNC35LibCtl.SNC3_5 SNC3_51 
      Left            =   2190
      OleObjectBlob   =   "frmGhost.frx":0000
      Top             =   630
   End
End
Attribute VB_Name = "frmGhost"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
