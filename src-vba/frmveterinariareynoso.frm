VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmveterinariareynoso 
   Caption         =   "VETERINARIA REYNOSO"
   ClientHeight    =   6345
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   10545
   OleObjectBlob   =   "frmveterinariareynoso.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmveterinariareynoso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub btnbusqueda_Click()
frmbusqueda.Show
End Sub

Private Sub btncitas_Click()
frmcita.Show
End Sub

Private Sub btnconsultas_Click()
frmconsultas1.Show
End Sub

Private Sub btndueños_Click()
frmregistrodueños1.Show
End Sub

Private Sub btnmascotas_Click()
frmregistromascotas1.Show
End Sub

Private Sub btnsalir_Click()
Application.Quit
End Sub

Private Sub btnvacunas_Click()
frmvacuna11.Show
End Sub

Private Sub btnveterinarios_Click()
frmregistroveterinarios1.Show
End Sub

Private Sub CommandButton1_Click()

End Sub

Private Sub UserForm_Click()

End Sub
