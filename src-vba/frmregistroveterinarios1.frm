VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmregistroveterinarios1 
   Caption         =   "REGISTRO Y CONSULTA DE VETERINARIOS"
   ClientHeight    =   8355.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15840
   OleObjectBlob   =   "frmregistroveterinarios1.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmregistroveterinarios1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Dim b, c, d, e, f, g, h, i As Variant

Private Sub TextBox1_Change()

End Sub

Private Sub btneliminarr_Click()
   
End Sub

Private Sub btncapturar_Click()
Dim nombre As String, especialidad As String
    Dim telefono As String, correo As String

    nombre = InputBox("Ingresa el nombre completo del veterinario", "NOMBRE")
    If nombre = "" Then Exit Sub
    txtnombreveterinario.Text = nombre

    especialidad = InputBox("Ingresa la especialidad del veterinario", "ESPECIALIDAD")
    txtespecialidad.Text = especialidad

    telefono = InputBox("Ingresa el teléfono del veterinario", "TELÉFONO")
    txttelefono.Text = telefono

    correo = InputBox("Ingresa el correo del veterinario", "CORREO")
    txtcorreo.Text = correo

    MsgBox "Datos capturados. Ahora presiona GUARDAR.", vbInformation
End Sub

Private Sub Label16_Click()

End Sub

Private Sub btnsalir_Click()
Unload Me
End Sub

Private Sub UserForm_Initialize()

    Dim ws As Worksheet
    Dim ultimaFila As Long

    Set ws = Sheets("Veterinarios")

    ultimaFila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    If ultimaFila = 1 And ws.Cells(1, 1).Value = "" Then
        txtid.Value = 1
    Else
        txtid.Value = Val(ws.Cells(ultimaFila, 1).Value) + 1
    End If

    Call CargarListBox

End Sub

Private Sub btnguardar_Click()
    Dim ws As Worksheet
    Set ws = Sheets("Veterinarios")
    Dim fila As Long
    fila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    ws.Cells(fila, 1).Value = txtid.Text
    ws.Cells(fila, 2).Value = txtnombreveterinario.Text
    ws.Cells(fila, 3).Value = txtespecialidad.Text
    ws.Cells(fila, 4).Value = txttelefono.Text
    ws.Cells(fila, 5).Value = txtcorreo.Text

    MsgBox "Veterinario guardado correctamente.", vbInformation

    Call CargarListBox
    Call LimpiarCampos

End Sub

Private Sub CargarListBox()

    Dim ws As Worksheet
    Dim i As Long
    Set ws = Sheets("Veterinarios")

    lstveterinarios.Clear
    lstveterinarios.ColumnCount = 5
    lstveterinarios.ColumnWidths = "30;120;100;80;110"

    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        lstveterinarios.AddItem ws.Cells(i, 1).Value                                ' ID
        lstveterinarios.List(lstveterinarios.ListCount - 1, 1) = ws.Cells(i, 2).Value ' Nombre completo
        lstveterinarios.List(lstveterinarios.ListCount - 1, 2) = ws.Cells(i, 3).Value ' Especialidad
        lstveterinarios.List(lstveterinarios.ListCount - 1, 3) = ws.Cells(i, 4).Value ' Telefono
        lstveterinarios.List(lstveterinarios.ListCount - 1, 4) = ws.Cells(i, 5).Value ' Correo
    Next i

End Sub

Private Sub LimpiarCampos()
    txtnombreveterinario.Text = ""
    txtespecialidad.Text = ""
    txttelefono.Text = ""
    txtcorreo.Text = ""
    Call UserForm_Initialize
End Sub

Private Sub btnlimpiar_Click()
    txtnombreveterinario.Text = ""
    txtespecialidad.Text = ""
    txttelefono.Text = ""
    txtcorreo.Text = ""
    Call UserForm_Initialize
End Sub

Private Sub lstveterinarios_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("Veterinarios")

    filaSeleccionada = lstveterinarios.ListIndex + 2

    txtid.Value = ws.Cells(filaSeleccionada, 1).Value
    txtnombreveterinario.Text = ws.Cells(filaSeleccionada, 2).Value
    txtespecialidad.Text = ws.Cells(filaSeleccionada, 3).Value
    txttelefono.Text = ws.Cells(filaSeleccionada, 4).Value
    txtcorreo.Text = ws.Cells(filaSeleccionada, 5).Value
End Sub

Private Sub btnmodificar_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("Veterinarios")

    If lstveterinarios.ListIndex = -1 Then
        MsgBox "Selecciona un veterinario de la lista para modificar.", vbExclamation
        Exit Sub
    End If

    filaSeleccionada = lstveterinarios.ListIndex + 2

    ws.Cells(filaSeleccionada, 2).Value = txtnombreveterinario.Text
    ws.Cells(filaSeleccionada, 3).Value = txtespecialidad.Text
    ws.Cells(filaSeleccionada, 4).Value = txttelefono.Text
    ws.Cells(filaSeleccionada, 5).Value = txtcorreo.Text

    MsgBox "Veterinario modificado correctamente.", vbInformation

    Call CargarListBox
    Call btnlimpiar_Click
End Sub

Private Sub btneliminar_Click()
 Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("Veterinarios")

    If lstveterinarios.ListIndex = -1 Then
        MsgBox "Selecciona un veterinario de la lista para eliminar.", "ELIMINAR", vbExclamation
        Exit Sub
    End If

    If MsgBox("¿Seguro que deseas eliminar este veterinario?", "ELIMINAR", vbYesNo + vbQuestion) = vbNo Then
        Exit Sub
    End If

    filaSeleccionada = lstveterinarios.ListIndex + 2
    ws.Rows(filaSeleccionada).Delete

    MsgBox "Veterinario eliminado correctamente.", vbInformation

    Call CargarListBox
    Call btnlimpiar_Click
End Sub

Private Sub btncaptrar_Click()
    
End Sub
