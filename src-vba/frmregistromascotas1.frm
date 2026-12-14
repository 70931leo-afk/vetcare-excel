VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmregistromascotas1 
   Caption         =   "REGISTRO Y CONSULTA DE MASCOTAS"
   ClientHeight    =   8355.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15840
   OleObjectBlob   =   "frmregistromascotas1.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmregistromascotas1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim b, c, d, e, f, g, h, i As Variant

Private Sub CommandButton1_Click()
Unload Me
frmveterinariareynoso.Show
End Sub

Private Sub btnsalir_Click()
Unload Me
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
    Call CargarComboDueños

End Sub

Private Sub CargarComboDueños()
    Dim ws As Worksheet
    Dim i As Long
    Set ws = Sheets("Duenos")

    cmbdueño.Clear
    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        cmbdueño.AddItem ws.Cells(i, 1).Value & " - " & ws.Cells(i, 2).Value
    Next i
End Sub

Private Sub btnguardar_Click()
    Dim ws As Worksheet
    Set ws = Sheets("mascotas")
    Dim fila As Long
    fila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    If cmbdueño.ListIndex = -1 Then
        MsgBox "Selecciona un dueño para esta mascota.", vbExclamation
        Exit Sub
    End If

    Dim idDueño As String
    idDueño = Split(cmbdueño.Value, " - ")(0)

    ws.Cells(fila, 1).Value = txtid.Text
    ws.Cells(fila, 2).Value = txtnombremascota.Text
    ws.Cells(fila, 3).Value = txtespecie.Text
    ws.Cells(fila, 4).Value = txtraza.Text
    ws.Cells(fila, 5).Value = txtsexo.Text
    ws.Cells(fila, 6).Value = txtfechanacimiento.Text
    ws.Cells(fila, 7).Value = txtcolor.Text
    ws.Cells(fila, 8).Value = txtpeso.Text
    ws.Cells(fila, 9).Value = idDueño

    MsgBox "Mascota guardada correctamente.", vbInformation

    Call CargarListBox
    Call LimpiarCampos

End Sub

Private Sub CargarListBox()

    Dim ws As Worksheet, wsD As Worksheet
    Dim i As Long
    Set ws = Sheets("mascotas")
    Set wsD = Sheets("Duenos")

    lstmascotas.Clear
    lstmascotas.ColumnCount = 6
    lstmascotas.ColumnWidths = "40;90;70;70;50;90"

    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        lstmascotas.AddItem ws.Cells(i, 1).Value
        lstmascotas.List(lstmascotas.ListCount - 1, 1) = ws.Cells(i, 2).Value
        lstmascotas.List(lstmascotas.ListCount - 1, 2) = ws.Cells(i, 3).Value
        lstmascotas.List(lstmascotas.ListCount - 1, 3) = ws.Cells(i, 4).Value
        lstmascotas.List(lstmascotas.ListCount - 1, 4) = ws.Cells(i, 5).Value
        lstmascotas.List(lstmascotas.ListCount - 1, 5) = BuscarNombreDueño(ws.Cells(i, 9).Value, wsD)
    Next i

End Sub

Private Function BuscarNombreDueño(idBuscado As String, wsD As Worksheet) As String
    Dim j As Long
    For j = 2 To wsD.Cells(wsD.Rows.Count, 1).End(xlUp).Row
        If wsD.Cells(j, 1).Value = idBuscado Then
            BuscarNombreDueño = wsD.Cells(j, 2).Value
            Exit Function
        End If
    Next j
    BuscarNombreDueño = "(no encontrado)"
End Function

Private Sub LimpiarCampos()
    txtnombremascota.Text = ""
    txtespecie.Text = ""
    txtraza.Text = ""
    txtsexo.Text = ""
    txtfechanacimiento.Text = ""
    txtcolor.Text = ""
    txtpeso.Text = ""
    cmbdueño.Value = ""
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
    cmbdueño.Value = ""
    Call UserForm_Initialize
End Sub

Private Sub lstmascotas_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("mascotas")

    filaSeleccionada = lstmascotas.ListIndex + 2

    txtid.Value = ws.Cells(filaSeleccionada, 1).Value
    txtnombremascota.Text = ws.Cells(filaSeleccionada, 2).Value
    txtespecie.Text = ws.Cells(filaSeleccionada, 3).Value
    txtraza.Text = ws.Cells(filaSeleccionada, 4).Value
    txtsexo.Text = ws.Cells(filaSeleccionada, 5).Value
    txtfechanacimiento.Text = ws.Cells(filaSeleccionada, 6).Value
    txtcolor.Text = ws.Cells(filaSeleccionada, 7).Value
    txtpeso.Text = ws.Cells(filaSeleccionada, 8).Value

    Dim idGuardado As String
    idGuardado = ws.Cells(filaSeleccionada, 9).Value

    Dim k As Long
    For k = 0 To cmbdueño.ListCount - 1
        If Split(cmbdueño.List(k), " - ")(0) = idGuardado Then
            cmbdueño.ListIndex = k
            Exit For
        End If
    Next k
End Sub

Private Sub btnmodificar_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("mascotas")

    If lstmascotas.ListIndex = -1 Then
        MsgBox "Selecciona una mascota de la lista para modificar.", vbExclamation
        Exit Sub
    End If

    If cmbdueño.ListIndex = -1 Then
        MsgBox "Selecciona un dueño para esta mascota.", vbExclamation
        Exit Sub
    End If

    Dim idDueño As String
    idDueño = Split(cmbdueño.Value, " - ")(0)

    filaSeleccionada = lstmascotas.ListIndex + 2

    ws.Cells(filaSeleccionada, 2).Value = txtnombremascota.Text
    ws.Cells(filaSeleccionada, 3).Value = txtespecie.Text
    ws.Cells(filaSeleccionada, 4).Value = txtraza.Text
    ws.Cells(filaSeleccionada, 5).Value = txtsexo.Text
    ws.Cells(filaSeleccionada, 6).Value = txtfechanacimiento.Text
    ws.Cells(filaSeleccionada, 7).Value = txtcolor.Text
    ws.Cells(filaSeleccionada, 8).Value = txtpeso.Text
    ws.Cells(filaSeleccionada, 9).Value = idDueño

    MsgBox "Mascota modificada correctamente.", vbInformation

    Call CargarListBox
    Call btnlimpiar_Click
End Sub

Private Sub btneliminar_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("mascotas")

    If lstmascotas.ListIndex = -1 Then
        MsgBox "Selecciona una mascota de la lista para eliminar.", "SELECCIONAR", vbExclamation
        Exit Sub
    End If

    If MsgBox("¿Seguro que deseas eliminar esta mascota?", "ELIMINAR", vbYesNo + vbQuestion) = vbNo Then
        Exit Sub
    End If

    filaSeleccionada = lstmascotas.ListIndex + 2
    ws.Rows(filaSeleccionada).Delete

    MsgBox "Mascota eliminada correctamente.", "ELIMINAR", vbInformation

    Call CargarListBox
    Call btnlimpiar_Click
End Sub

Private Sub btncaptrar_Click()
    Dim nombre As String, especie As String, raza As String
    Dim sexo As String, fecha As String, color As String, peso As String

    nombre = InputBox("Ingresa el nombre de la mascota", "NOMBRE")
    If nombre = "" Then Exit Sub
    txtnombremascota.Text = nombre

    especie = InputBox("Ingresa la especie de la mascota", "ESPECIE")
    txtespecie.Text = especie

    raza = InputBox("Ingresa la raza de la mascota", "RAZA")
    txtraza.Text = raza

    sexo = InputBox("Ingresa el sexo de la mascota", "SEXO")
    txtsexo.Text = sexo

    fecha = InputBox("Ingresa la fecha de nacimiento de la mascota", "FECHA")
    txtfechanacimiento.Text = fecha

    color = InputBox("Ingresa el color de la mascota", "COLOR")
    txtcolor.Text = color

    peso = InputBox("Ingresa el peso de la mascota", "PESO")
    txtpeso.Text = peso

    MsgBox "Ahora selecciona el dueño en la lista y presiona GUARDAR.", vbInformation
End Sub
