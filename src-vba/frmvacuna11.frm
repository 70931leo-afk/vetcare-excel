VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmvacuna11 
   Caption         =   "CONTROL DE VACUNAS"
   ClientHeight    =   8355.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15840
   OleObjectBlob   =   "frmvacuna11.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmvacuna11"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim b, c, d, e, f, g, h, i As Variant

Private Sub btncaptrar_Click()

End Sub

Private Sub btncaptúrar_Click()

End Sub

Private Sub btnsalir_Click()
Unload Me
End Sub

Private Sub Label12_Click()

End Sub

Private Sub Label14_Click()

End Sub

Private Sub UserForm_Initialize()

    Dim ws As Worksheet
    Dim ultimaFila As Long

    Set ws = Sheets("vacunas")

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
    Set ws = Sheets("vacunas")
    If VacunaDuplicada(ws, txtnombrevacuna.Text, txtespecie.Text) Then
        MsgBox "Esa vacuna ya está registrada para esa especie.", vbExclamation
        Exit Sub
    End If
    Dim fila As Long
    fila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    ws.Cells(fila, 1).Value = txtid.Text
    ws.Cells(fila, 2).Value = txtnombrevacuna.Text
    ws.Cells(fila, 3).Value = txtespecie.Text
    ws.Cells(fila, 4).Value = txtdosis.Text
    ws.Cells(fila, 5).Value = txtfrecuencia.Text
    ws.Cells(fila, 6).Value = txtobservaciones.Text

    MsgBox "Vacuna guardada correctamente.", vbInformation

    Call CargarListBox
    Call LimpiarCampos

End Sub

Private Sub CargarListBox()

    Dim ws As Worksheet
    Dim i As Long
    Set ws = Sheets("vacunas")

    lstvacunas.Clear
    lstvacunas.ColumnCount = 6
    lstvacunas.ColumnWidths = "30;100;80;70;80;110"

    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        lstvacunas.AddItem ws.Cells(i, 1).Value
        lstvacunas.List(lstvacunas.ListCount - 1, 1) = ws.Cells(i, 2).Value
        lstvacunas.List(lstvacunas.ListCount - 1, 2) = ws.Cells(i, 3).Value
        lstvacunas.List(lstvacunas.ListCount - 1, 3) = ws.Cells(i, 4).Value
        lstvacunas.List(lstvacunas.ListCount - 1, 4) = ws.Cells(i, 5).Value
        lstvacunas.List(lstvacunas.ListCount - 1, 5) = ws.Cells(i, 6).Value
    Next i

End Sub

Private Sub LimpiarCampos()
    txtnombrevacuna.Text = ""
    txtespecie.Text = ""
    txtdosis.Text = ""
    txtfrecuencia.Text = ""
    txtobservaciones.Text = ""
    Call UserForm_Initialize
End Sub

Private Sub btnlimpiar_Click()
    txtnombrevacuna.Text = ""
    txtespecie.Text = ""
    txtdosis.Text = ""
    txtfrecuencia.Text = ""
    txtobservaciones.Text = ""
    Call UserForm_Initialize
End Sub

Private Sub lstvacunas_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("vacunas")

    filaSeleccionada = lstvacunas.ListIndex + 2

    txtid.Value = ws.Cells(filaSeleccionada, 1).Value
    txtnombrevacuna.Text = ws.Cells(filaSeleccionada, 2).Value
    txtespecie.Text = ws.Cells(filaSeleccionada, 3).Value
    txtdosis.Text = ws.Cells(filaSeleccionada, 4).Value
    txtfrecuencia.Text = ws.Cells(filaSeleccionada, 5).Value
    txtobservaciones.Text = ws.Cells(filaSeleccionada, 6).Value
End Sub

Private Sub btnmodificar_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("vacunas")

    If lstvacunas.ListIndex = -1 Then
        MsgBox "Selecciona una vacuna de la lista para modificar.", vbExclamation
        Exit Sub
    End If

    filaSeleccionada = lstvacunas.ListIndex + 2

    ws.Cells(filaSeleccionada, 2).Value = txtnombrevacuna.Text
    ws.Cells(filaSeleccionada, 3).Value = txtespecie.Text
    ws.Cells(filaSeleccionada, 4).Value = txtdosis.Text
    ws.Cells(filaSeleccionada, 5).Value = txtfrecuencia.Text
    ws.Cells(filaSeleccionada, 6).Value = txtobservaciones.Text

    MsgBox "Vacuna modificada correctamente.", vbInformation

    Call CargarListBox
    Call btnlimpiar_Click
End Sub

Private Sub btneliminar_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("vacunas")

    If lstvacunas.ListIndex = -1 Then
        MsgBox "Selecciona una vacuna de la lista para eliminar.", vbExclamation, "SELECCIONAR"
        Exit Sub
    End If

    If MsgBox("¿Seguro que deseas eliminar esta vacuna?", vbYesNo + vbQuestion, "ELIMINAR") = vbNo Then
        Exit Sub
    End If

    filaSeleccionada = lstvacunas.ListIndex + 2
    ws.Rows(filaSeleccionada).Delete

    MsgBox "Vacuna eliminada correctamente.", vbInformation, "ELIMINAR"

    Call CargarListBox
    Call btnlimpiar_Click
End Sub

Private Sub btncapturar_Click()
    Dim nombre As String, especie As String
    Dim dosis As String, frecuencia As String, observaciones As String

    nombre = InputBox("Ingresa el nombre de la vacuna", "NOMBRE")
    If nombre = "" Then Exit Sub
    txtnombrevacuna.Text = nombre

    especie = InputBox("Ingresa la especie a la que aplica", "ESPECIE")
    txtespecie.Text = especie

    dosis = InputBox("Ingresa la dosis", "DOSIS")
    txtdosis.Text = dosis

    frecuencia = InputBox("Ingresa la frecuencia de aplicación", "FRECUENCIA")
    txtfrecuencia.Text = frecuencia

    observaciones = InputBox("Ingresa observaciones adicionales", "OBSERVACIONES")
    txtobservaciones.Text = observaciones

    MsgBox "Datos capturados. Ahora presiona GUARDAR.", vbInformation
End Sub
Private Function VacunaDuplicada(ws As Worksheet, nombre As String, especie As String) As Boolean
    Dim i As Long
    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If LCase(Trim(ws.Cells(i, 2).Value)) = LCase(Trim(nombre)) And _
           LCase(Trim(ws.Cells(i, 3).Value)) = LCase(Trim(especie)) Then
            VacunaDuplicada = True
            Exit Function
        End If
    Next i
End Function

