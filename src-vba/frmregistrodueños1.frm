VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmregistrodueños1 
   Caption         =   "REGISTRO Y CONSULTA DE DUEÑOS"
   ClientHeight    =   8355.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15840
   OleObjectBlob   =   "frmregistrodueños1.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmregistrodueños1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim b, c, d, e, f, g, h, i As Variant

Private Sub CommandButton1_Click()

End Sub

Private Sub btnsalir_Click()
Unload Me
End Sub

Private Sub UserForm_Initialize()

    Dim ws As Worksheet
    Dim ultimaFila As Long

    Set ws = Sheets("Duenos")

    ultimaFila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    If ultimaFila = 1 And ws.Cells(1, 1).Value = "" Then
        txtiddueño.Value = 1
    Else
        txtiddueño.Value = Val(ws.Cells(ultimaFila, 1).Value) + 1
    End If

    Call CargarListBox

End Sub

Private Sub btnguardar_Click()
    Dim ws As Worksheet
    Set ws = Sheets("Duenos")
    If Not TelefonoValido(txttelefono.Text) Then
        MsgBox "Teléfono no válido. Escribe 10 dígitos, solo números.", vbExclamation
        Exit Sub
    End If
    Dim fila As Long
    fila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    ws.Cells(fila, 1).Value = txtiddueño.Text
    ws.Cells(fila, 2).Value = txtnombredueño.Text
    ws.Cells(fila, 3).Value = txttelefono.Text
    ws.Cells(fila, 4).Value = txtcontactoemergencia.Text
    ws.Cells(fila, 5).Value = txtcorreo.Text
    ws.Cells(fila, 6).Value = txtdireccion.Text

    MsgBox "Dueño guardado correctamente.", vbInformation

    Call CargarListBox
    Call LimpiarCampos

End Sub

Private Sub CargarListBox()

    Dim ws As Worksheet
    Dim i As Long
    Set ws = Sheets("Duenos")

    lstduenos.Clear
    lstduenos.ColumnCount = 6
    lstduenos.ColumnWidths = "30;90;70;90;90;110"

    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        lstduenos.AddItem ws.Cells(i, 1).Value                              ' ID
        lstduenos.List(lstduenos.ListCount - 1, 1) = ws.Cells(i, 2).Value   ' Nombre
        lstduenos.List(lstduenos.ListCount - 1, 2) = ws.Cells(i, 3).Value   ' Telefono
        lstduenos.List(lstduenos.ListCount - 1, 3) = ws.Cells(i, 4).Value   ' Contacto emergencia
        lstduenos.List(lstduenos.ListCount - 1, 4) = ws.Cells(i, 5).Value   ' Correo
        lstduenos.List(lstduenos.ListCount - 1, 5) = ws.Cells(i, 6).Value   ' Direccion
    Next i

End Sub

Private Sub LimpiarCampos()
    txtnombredueño.Text = ""
    txttelefono.Text = ""
    txtcontactoemergencia.Text = ""
    txtcorreo.Text = ""
    txtdireccion.Text = ""
    Call UserForm_Initialize
End Sub

Private Sub btnlimpiar_Click()
    txtnombredueño.Text = ""
    txttelefono.Text = ""
    txtcontactoemergencia.Text = ""
    txtcorreo.Text = ""
    txtdireccion.Text = ""
    Call UserForm_Initialize
End Sub

Private Sub lstduenos_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("Duenos")

    filaSeleccionada = lstduenos.ListIndex + 2

    txtiddueño.Value = ws.Cells(filaSeleccionada, 1).Value
    txtnombredueño.Text = ws.Cells(filaSeleccionada, 2).Value
    txttelefono.Text = ws.Cells(filaSeleccionada, 3).Value
    txtcontactoemergencia.Text = ws.Cells(filaSeleccionada, 4).Value
    txtcorreo.Text = ws.Cells(filaSeleccionada, 5).Value
    txtdireccion.Text = ws.Cells(filaSeleccionada, 6).Value
End Sub

Private Sub btnmodificar_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("Duenos")

    If lstduenos.ListIndex = -1 Then
        MsgBox "Selecciona un dueño de la lista para modificar.", vbExclamation
        Exit Sub
    End If

    filaSeleccionada = lstduenos.ListIndex + 2

    ws.Cells(filaSeleccionada, 2).Value = txtnombredueño.Text
    ws.Cells(filaSeleccionada, 3).Value = txttelefono.Text
    ws.Cells(filaSeleccionada, 4).Value = txtcontactoemergencia.Text
    ws.Cells(filaSeleccionada, 5).Value = txtcorreo.Text
    ws.Cells(filaSeleccionada, 6).Value = txtdireccion.Text

    MsgBox "Dueño modificado correctamente.", vbInformation

    Call CargarListBox
    Call btnlimpiar_Click
End Sub

Private Sub btneliminar_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("Duenos")

    If lstduenos.ListIndex = -1 Then
        MsgBox "Selecciona un dueño de la lista para eliminar.", vbExclamation
        Exit Sub
    End If

    If MsgBox("¿Seguro que deseas eliminar este dueño?", vbYesNo + vbQuestion) = vbNo Then
        Exit Sub
    End If

    filaSeleccionada = lstduenos.ListIndex + 2
    ws.Rows(filaSeleccionada).Delete

    MsgBox "Dueño eliminado correctamente.", vbInformation

    Call CargarListBox
    Call btnlimpiar_Click
End Sub

Private Sub btncaptrar_Click()
    Dim nombre As String, telefono As String, contactoEmergencia As String
    Dim correo As String, direccion As String

    nombre = InputBox("Ingresa el nombre del dueño", "NOMBRE")
    If nombre = "" Then Exit Sub
    txtnombredueño.Text = nombre

    telefono = InputBox("Ingresa el teléfono del dueño", "TELÉFONO")
    txttelefono.Text = telefono

    contactoEmergencia = InputBox("Ingresa el contacto de emergencia", "CONTACTO DE EMERGENCIA")
    txtcontactoemergencia.Text = contactoEmergencia

    correo = InputBox("Ingresa el correo del dueño", "CORREO")
    txtcorreo.Text = correo

    direccion = InputBox("Ingresa la dirección del dueño", "DIRECCIÓN")
    txtdireccion.Text = direccion

    MsgBox "Datos capturados. Ahora presiona GUARDAR.", vbInformation
End Sub
Private Function TelefonoValido(txt As String) As Boolean
    TelefonoValido = (txt Like "##########")
End Function
