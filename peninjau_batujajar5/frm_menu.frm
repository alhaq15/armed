VERSION 5.00
Begin VB.Form frm_menu 
   Caption         =   "Form2"
   ClientHeight    =   9135
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3405
   LinkTopic       =   "Form2"
   ScaleHeight     =   9135
   ScaleWidth      =   3405
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmd_menu 
      Caption         =   "KOREKSI PENINJAU"
      Height          =   1350
      Index           =   5
      Left            =   120
      TabIndex        =   4
      Top             =   3840
      Width           =   3150
   End
   Begin VB.CommandButton cmd_menu 
      Caption         =   "BERITA KE REKAN"
      Height          =   1350
      Index           =   4
      Left            =   120
      TabIndex        =   3
      Top             =   7440
      Width           =   3150
   End
   Begin VB.CommandButton cmd_menu 
      Height          =   1350
      Index           =   3
      Left            =   120
      Picture         =   "frm_menu.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   5640
      Width           =   3150
   End
   Begin VB.CommandButton cmd_menu 
      Caption         =   "PERMINTAAN TEMBAKAN"
      Height          =   1350
      Index           =   2
      Left            =   120
      TabIndex        =   1
      Top             =   2040
      Width           =   3150
   End
   Begin VB.CommandButton cmd_menu 
      Height          =   1350
      Index           =   1
      Left            =   120
      Picture         =   "frm_menu.frx":7AD0
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   360
      Width           =   3150
   End
End
Attribute VB_Name = "frm_menu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
