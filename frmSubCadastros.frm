VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmSubCadastros 
   Caption         =   "Menu de Cadastros"
   ClientHeight    =   3420
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4755
   OleObjectBlob   =   "frmSubCadastros.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmSubCadastros"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub cmdUnidades_Click()
    Me.Hide: frmUnidades.Show
End Sub
Private Sub cmdMarcas_Click()
    Me.Hide: frmMarcas.Show
End Sub
Private Sub cmdVoltar_Click()
    Unload Me
    frmDashboard.Show
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
        frmDashboard.Show
    End If
End Sub
