VERSION 5.00
Begin VB.Form frm_data 
   Caption         =   "fully data"
   ClientHeight    =   2085
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   15120
   LinkTopic       =   "Form2"
   ScaleHeight     =   2085
   ScaleWidth      =   15120
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txt_datadekrip 
      Appearance      =   0  'Flat
      Height          =   855
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   1
      Top             =   1080
      Width           =   14895
   End
   Begin VB.TextBox txt_data 
      Appearance      =   0  'Flat
      Height          =   855
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   120
      Width           =   14895
   End
End
Attribute VB_Name = "frm_data"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub txt_data_DblClick()
    frm_data.Hide
End Sub

Private Sub txt_data_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF10 Then
        txt_datadekrip.Text = sisuma
    End If
End Sub
