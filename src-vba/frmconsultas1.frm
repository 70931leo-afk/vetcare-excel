VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmconsultas1 
   Caption         =   "REGISTRO Y CONSULTA "
   ClientHeight    =   8355.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15840
   OleObjectBlob   =   "frmconsultas1.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmconsultas1"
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

Private Sub Label20_Click()

End Sub

Private Sub UserForm_Initialize()

    Dim ws As Worksheet
    Dim ultimaFila As Long

    Set ws = Sheets("Consultas")

    ultimaFila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    If ultimaFila = 1 And ws.Cells(1, 1).Value = "" Then
        txtid.Value = 1
    Else
        txtid.Value = Val(ws.Cells(ultimaFila, 1).Value) + 1
    End If

    Call CargarListBox
    Call CargarComboMascotas
    Call CargarComboDuenos
    Call CargarComboVeterinarios

End Sub

Private Sub CargarComboMascotas()
    Dim ws As Worksheet
    Dim i As Long
    Set ws = Sheets("mascotas")

    cmbmascota.Clear
    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        cmbmascota.AddItem ws.Cells(i, 1).Value & " - " & ws.Cells(i, 2).Value
    Next i
End Sub

Private Sub CargarComboDuenos()
    Dim ws As Worksheet
    Dim i As Long
    Set ws = Sheets("Duenos")

    cmbdueno.Clear
    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        cmbdueno.AddItem ws.Cells(i, 1).Value & " - " & ws.Cells(i, 2).Value
    Next i
End Sub

Private Sub CargarComboVeterinarios()
    Dim ws As Worksheet
    Dim i As Long
    Set ws = Sheets("Veterinarios")

    cmbveterinario.Clear
    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        cmbveterinario.AddItem ws.Cells(i, 1).Value & " - " & ws.Cells(i, 2).Value
    Next i
End Sub

Private Sub btnguardar_Click()
    Dim ws As Worksheet
    Set ws = Sheets("Consultas")
    Dim fila As Long
    fila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    If cmbmascota.ListIndex = -1 Then
        MsgBox "Selecciona una mascota.", vbExclamation
        Exit Sub
    End If
    If cmbdueno.ListIndex = -1 Then
        MsgBox "Selecciona un dueño.", vbExclamation
        Exit Sub
    End If
    If cmbveterinario.ListIndex = -1 Then
        MsgBox "Selecciona un veterinario.", vbExclamation
        Exit Sub
    End If

    Dim idMascota As String, idDueno As String, idVet As String
    idMascota = Split(cmbmascota.Value, " - ")(0)
    idDueno = Split(cmbdueno.Value, " - ")(0)
    idVet = Split(cmbveterinario.Value, " - ")(0)

    ws.Cells(fila, 1).Value = txtid.Text
    ws.Cells(fila, 2).Value = idMascota
    ws.Cells(fila, 3).Value = idDueno
    ws.Cells(fila, 4).Value = idVet
    ws.Cells(fila, 5).Value = txtfecha.Text
    ws.Cells(fila, 6).Value = txtmotivo.Text
    ws.Cells(fila, 7).Value = txtdiagnostico.Text
    ws.Cells(fila, 8).Value = txttratamiento.Text
    ws.Cells(fila, 9).Value = txtobservaciones.Text

    MsgBox "Consulta guardada correctamente.", vbInformation

    Call CargarListBox
    Call LimpiarCampos

End Sub

Private Sub CargarListBox()

    Dim ws As Worksheet, wsM As Worksheet, wsD As Worksheet, wsV As Worksheet
    Dim i As Long
    Set ws = Sheets("Consultas")
    Set wsM = Sheets("mascotas")
    Set wsD = Sheets("Duenos")
    Set wsV = Sheets("Veterinarios")

    lstconsultas.Clear
    lstconsultas.ColumnCount = 6
    lstconsultas.ColumnWidths = "40;90;90;90;70;110"

    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        lstconsultas.AddItem ws.Cells(i, 1).Value
        lstconsultas.List(lstconsultas.ListCount - 1, 1) = BuscarValor(ws.Cells(i, 2).Value, wsM, 2)
        lstconsultas.List(lstconsultas.ListCount - 1, 2) = BuscarValor(ws.Cells(i, 3).Value, wsD, 2)
        lstconsultas.List(lstconsultas.ListCount - 1, 3) = BuscarValor(ws.Cells(i, 4).Value, wsV, 2)
        lstconsultas.List(lstconsultas.ListCount - 1, 4) = ws.Cells(i, 5).Value
        lstconsultas.List(lstconsultas.ListCount - 1, 5) = ws.Cells(i, 6).Value
    Next i

End Sub

Private Function BuscarValor(idBuscado As String, wsBuscar As Worksheet, columnaDato As Long) As String
    Dim j As Long
    For j = 2 To wsBuscar.Cells(wsBuscar.Rows.Count, 1).End(xlUp).Row
        If wsBuscar.Cells(j, 1).Value = idBuscado Then
            BuscarValor = wsBuscar.Cells(j, columnaDato).Value
            Exit Function
        End If
    Next j
    BuscarValor = "(no encontrado)"
End Function

Private Sub LimpiarCampos()
    cmbmascota.Value = ""
    cmbdueno.Value = ""
    cmbveterinario.Value = ""
    txtfecha.Text = ""
    txtmotivo.Text = ""
    txtdiagnostico.Text = ""
    txttratamiento.Text = ""
    txtobservaciones.Text = ""
    Call UserForm_Initialize
End Sub

Private Sub btnlimpiar_Click()
    cmbmascota.Value = ""
    cmbdueno.Value = ""
    cmbveterinario.Value = ""
    txtfecha.Text = ""
    txtmotivo.Text = ""
    txtdiagnostico.Text = ""
    txttratamiento.Text = ""
    txtobservaciones.Text = ""
    Call UserForm_Initialize
End Sub

Private Sub lstconsultas_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("Consultas")

    filaSeleccionada = lstconsultas.ListIndex + 2

    txtid.Value = ws.Cells(filaSeleccionada, 1).Value
    txtfecha.Text = ws.Cells(filaSeleccionada, 5).Value
    txtmotivo.Text = ws.Cells(filaSeleccionada, 6).Value
    txtdiagnostico.Text = ws.Cells(filaSeleccionada, 7).Value
    txttratamiento.Text = ws.Cells(filaSeleccionada, 8).Value
    txtobservaciones.Text = ws.Cells(filaSeleccionada, 9).Value

    Dim idMascotaGuardado As String, idDuenoGuardado As String, idVetGuardado As String
    idMascotaGuardado = ws.Cells(filaSeleccionada, 2).Value
    idDuenoGuardado = ws.Cells(filaSeleccionada, 3).Value
    idVetGuardado = ws.Cells(filaSeleccionada, 4).Value

    Dim k As Long
    For k = 0 To cmbmascota.ListCount - 1
        If Split(cmbmascota.List(k), " - ")(0) = idMascotaGuardado Then
            cmbmascota.ListIndex = k
            Exit For
        End If
    Next k

    For k = 0 To cmbdueno.ListCount - 1
        If Split(cmbdueno.List(k), " - ")(0) = idDuenoGuardado Then
            cmbdueno.ListIndex = k
            Exit For
        End If
    Next k

    For k = 0 To cmbveterinario.ListCount - 1
        If Split(cmbveterinario.List(k), " - ")(0) = idVetGuardado Then
            cmbveterinario.ListIndex = k
            Exit For
        End If
    Next k

End Sub

Private Sub btnmodificar_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("Consultas")

    If lstconsultas.ListIndex = -1 Then
        MsgBox "Selecciona una consulta de la lista para modificar.", vbExclamation
        Exit Sub
    End If
    If cmbmascota.ListIndex = -1 Or cmbdueno.ListIndex = -1 Or cmbveterinario.ListIndex = -1 Then
        MsgBox "Selecciona mascota, dueño y veterinario.", vbExclamation
        Exit Sub
    End If

    Dim idMascota As String, idDueno As String, idVet As String
    idMascota = Split(cmbmascota.Value, " - ")(0)
    idDueno = Split(cmbdueno.Value, " - ")(0)
    idVet = Split(cmbveterinario.Value, " - ")(0)

    filaSeleccionada = lstconsultas.ListIndex + 2

    ws.Cells(filaSeleccionada, 2).Value = idMascota
    ws.Cells(filaSeleccionada, 3).Value = idDueno
    ws.Cells(filaSeleccionada, 4).Value = idVet
    ws.Cells(filaSeleccionada, 5).Value = txtfecha.Text
    ws.Cells(filaSeleccionada, 6).Value = txtmotivo.Text
    ws.Cells(filaSeleccionada, 7).Value = txtdiagnostico.Text
    ws.Cells(filaSeleccionada, 8).Value = txttratamiento.Text
    ws.Cells(filaSeleccionada, 9).Value = txtobservaciones.Text

    MsgBox "Consulta modificada correctamente.", vbInformation

    Call CargarListBox
    Call btnlimpiar_Click
End Sub

Private Sub btneliminar_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("Consultas")

    If lstconsultas.ListIndex = -1 Then
        MsgBox "Selecciona una consulta de la lista para eliminar.", vbExclamation
        Exit Sub
    End If

    If MsgBox("¿Seguro que deseas eliminar esta consulta?", vbYesNo + vbQuestion) = vbNo Then
        Exit Sub
    End If

    filaSeleccionada = lstconsultas.ListIndex + 2
    ws.Rows(filaSeleccionada).Delete

    MsgBox "Consulta eliminada correctamente.", vbInformation, "VET CARE"

    Call CargarListBox
    Call btnlimpiar_Click
End Sub

Private Sub btncapturar_Click()
    Dim fecha As String, motivo As String
    Dim diagnostico As String, tratamiento As String, observaciones As String

    fecha = InputBox("Ingresa la fecha de la consulta (dd/mm/aaaa)", "FECHA")
    If fecha = "" Then Exit Sub
    txtfecha.Text = fecha

    motivo = InputBox("Ingresa el motivo de la consulta", "MOTIVO")
    txtmotivo.Text = motivo

    diagnostico = InputBox("Ingresa el diagnóstico", "DIAGNÓSTICO")
    txtdiagnostico.Text = diagnostico

    tratamiento = InputBox("Ingresa el tratamiento", "TRATAMIENTO")
    txttratamiento.Text = tratamiento

    observaciones = InputBox("Ingresa observaciones adicionales", "OBSERVACIONES")
    txtobservaciones.Text = observaciones

    MsgBox "Ahora selecciona mascota, dueño y veterinario, luego presiona GUARDAR.", vbInformation
End Sub
