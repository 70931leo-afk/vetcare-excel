VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmregistromascotas 
   Caption         =   "REGISTRO Y CONSULTA DE MASCOTAS"
   ClientHeight    =   8355.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15840
   OleObjectBlob   =   "frmregistromascotas.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmregistromascotas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim b, c, d, e, f, g, h, i As Variant

Private Sub btncaptrar_Click()
b = InputBox("INGRESA EL NOMBRE DE LA MASCOTA", "NOMBRE")
txtnombremascota.Text = b

c = InputBox("INGRESA  LA ESPECIE DE LA MASCOTA", "ESPECIE")
txtespecie.Text = c

d = InputBox("INGRESA LA RAZA DE LA MASCOTA", "RAZA")
txtraza.Text = d

e = InputBox("INGRESA EL SEXO DE LA MASCOTA", "SEXO")
txtsexo.Text = e

f = InputBox("INGRESA LA FECHA DE NACIMIENTO DE LA MASCOTA", "FECHA")
txtfechanacimiento.Text = f

g = InputBox("INGRESA EL COLOR DE LA MASCOTA", "COLOR")
txtcolor.Text = g

h = InputBox("INGRESA EL PESO DE LA MASCOTA", "PESO")
txtpeso.Text = h

i = InputBox("INGRESA EL DUEÑO DE LA MASCOTA", "DUEÑO")
txtdueño.Text = i
End Sub

Private Sub btneliminar_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("mascotas")

    If lstmascotas.ListIndex = -1 Then
        MsgBox "Selecciona una mascota de la lista para eliminar.", vbExclamation
        Exit Sub
    End If

    If MsgBox("¿Seguro que deseas eliminar esta mascota?", vbYesNo + vbQuestion) = vbNo Then
        Exit Sub
    End If

    filaSeleccionada = lstmascotas.ListIndex + 2
    ws.Rows(filaSeleccionada).Delete

    MsgBox "Mascota eliminada correctamente.", vbInformation

    Call CargarListBox
    Call btnlimpiar_Click
End Sub

Private Sub btnguardar_Click()
Dim ws As Worksheet
    Set ws = Sheets("mascotas")
    Dim fila As Long
    fila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1  ' <- busca última fila en columna A
    
    
    
    ws.Cells(fila, 1).Value = txtid.Text
    ws.Cells(fila, 2).Value = txtnombremascota.Text
    ws.Cells(fila, 3).Value = txtespecie.Text
    ws.Cells(fila, 4).Value = txtraza.Text
    ws.Cells(fila, 5).Value = txtsexo.Text
    ws.Cells(fila, 6).Value = txtfechanacimiento.Text
    ws.Cells(fila, 7).Value = txtcolor.Text
    ws.Cells(fila, 8).Value = txtpeso.Text
    ws.Cells(fila, 9).Value = txtdueño.Text
    MsgBox "Mascota guardada correctamente.", vbInformation
    Call CargarListBox
    Call LimpiarCampos
    
End Sub
Private Sub CargarListBox()

    Dim ws As Worksheet
    Dim i As Long
    Set ws = Sheets("mascotas")

    lstmascotas.Clear
    lstmascotas.ColumnCount = 6
    lstmascotas.ColumnWidths = "40;90;70;70;50;90"

    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        lstmascotas.AddItem ws.Cells(i, 1).Value
        lstmascotas.List(lstmascotas.ListCount - 1, 1) = ws.Cells(i, 2).Value
        lstmascotas.List(lstmascotas.ListCount - 1, 2) = ws.Cells(i, 3).Value
        lstmascotas.List(lstmascotas.ListCount - 1, 3) = ws.Cells(i, 4).Value
        lstmascotas.List(lstmascotas.ListCount - 1, 4) = ws.Cells(i, 5).Value
        lstmascotas.List(lstmascotas.ListCount - 1, 5) = ws.Cells(i, 9).Value
    Next i

End Sub

Private Sub LimpiarCampos()
    txtnombremascota.Text = ""
    txtespecie.Text = ""
    txtraza.Text = ""
    txtsexo.Text = ""
    txtfechanacimiento.Text = ""
    txtcolor.Text = ""
    txtpeso.Text = ""
    txtdueño.Text = ""
    Call UserForm_Initialize
End Sub

Private Sub btnlimpiar_Click()
    txtnombremascota.Text = ""
    txtespecie.Text = ""
    txtraza.Text = ""
    txtsexo.Text = ""
    txtfechanacimiento.Text = ""
    txtcolor.Text = ""
    txtpeso.Text = ""
    txtdueño.Text = ""
    Call UserForm_Initialize
End Sub

Private Sub btnmodificar_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("mascotas")

    If lstmascotas.ListIndex = -1 Then
        MsgBox "Selecciona una mascota de la lista para modificar.", vbExclamation
        Exit Sub
    End If

    filaSeleccionada = lstmascotas.ListIndex + 2

    ws.Cells(filaSeleccionada, 2).Value = txtnombremascota.Text
    ws.Cells(filaSeleccionada, 3).Value = txtespecie.Text
    ws.Cells(filaSeleccionada, 4).Value = txtraza.Text
    ws.Cells(filaSeleccionada, 5).Value = txtsexo.Text
    ws.Cells(filaSeleccionada, 6).Value = txtfechanacimiento.Text
    ws.Cells(filaSeleccionada, 7).Value = txtcolor.Text
    ws.Cells(filaSeleccionada, 8).Value = txtpeso.Text
    ws.Cells(filaSeleccionada, 9).Value = txtdueño.Text

    MsgBox "Mascota modificada correctamente.", vbInformation

    Call CargarListBox
    Call btnlimpiar_Click
End Sub

Private Sub Label7_Click()

End Sub

Private Sub lstmascotas_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("mascotas")

    filaSeleccionada = lstmascotas.ListIndex + 2  ' +2 porque fila 1 son encabezados y ListIndex empieza en 0

    txtid.Value = ws.Cells(filaSeleccionada, 1).Value
    txtnombremascota.Text = ws.Cells(filaSeleccionada, 2).Value
    txtespecie.Text = ws.Cells(filaSeleccionada, 3).Value
    txtraza.Text = ws.Cells(filaSeleccionada, 4).Value
    txtsexo.Text = ws.Cells(filaSeleccionada, 5).Value
    txtfechanacimiento.Text = ws.Cells(filaSeleccionada, 6).Value
    txtcolor.Text = ws.Cells(filaSeleccionada, 7).Value
    txtpeso.Text = ws.Cells(filaSeleccionada, 8).Value
    txtdueño.Text = ws.Cells(filaSeleccionada, 9).Value
End Sub



Private Sub UserForm_Initialize()

    Dim ws As Worksheet
    Dim ultimaFila As Long

    Set ws = Sheets("mascotas")

    ultimaFila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    If ultimaFila = 1 And ws.Cells(1, 1).Value = "" Then
        txtid.Value = 1
    Else
        txtid.Value = Val(ws.Cells(ultimaFila, 1).Value) + 1
    End If
    
    Call CargarListBox
    
End Sub
