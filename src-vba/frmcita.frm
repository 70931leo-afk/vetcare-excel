VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmcita 
   Caption         =   "REGISTRO Y CONSULTA DE CITAS"
   ClientHeight    =   8355.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15840
   OleObjectBlob   =   "frmcita.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmcita"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim b, c, d, e, f, g, h, i As Variant

Private Sub btnsalir_Click()
Unload Me
End Sub

Private Sub Label24_Click()

End Sub

Private Sub UserForm_Initialize()

    Dim ws As Worksheet
    Dim ultimaFila As Long

    Set ws = Sheets("Citas")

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
    Call CargarComboEstado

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

Private Sub CargarComboEstado()
    cmbestado.Clear
    cmbestado.AddItem "Pendiente"
    cmbestado.AddItem "Confirmada"
    cmbestado.AddItem "Cancelada"
    cmbestado.AddItem "Atendida"
    cmbestado.Value = "Pendiente"
End Sub

Private Sub btnguardar_Click()
    Dim ws As Worksheet
    Set ws = Sheets("Citas")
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
    If Not FechaValida(txtfechacita.Text) Then
        MsgBox "Fecha no válida. Usa el formato dd/mm/aaaa.", vbExclamation
        Exit Sub
    End If
    If Not HoraValida(txthoracita.Text) Then
        MsgBox "Hora no válida. Usa el formato hh:mm (00:00 a 23:59).", vbExclamation
        Exit Sub
    End If

    Dim idMascota As String, idDueno As String, idVet As String
    idMascota = Split(cmbmascota.Value, " - ")(0)
    idDueno = Split(cmbdueno.Value, " - ")(0)
    idVet = Split(cmbveterinario.Value, " - ")(0)

    ws.Cells(fila, 1).Value = SiguienteID(ws)
    ws.Cells(fila, 2).Value = idMascota
    ws.Cells(fila, 3).Value = idDueno
    ws.Cells(fila, 4).Value = idVet
    ws.Cells(fila, 5).Value = txtfechacita.Text
    ws.Cells(fila, 6).Value = txthoracita.Text
    ws.Cells(fila, 7).Value = txtmotivo.Text
    ws.Cells(fila, 8).Value = cmbestado.Value

    MsgBox "Cita guardada correctamente.", vbInformation

    Call CargarListBox
    Call LimpiarCampos

End Sub

Private Sub CargarListBox()

    Dim ws As Worksheet, wsM As Worksheet, wsD As Worksheet, wsV As Worksheet
    Dim i As Long
    Set ws = Sheets("Citas")
    Set wsM = Sheets("mascotas")
    Set wsD = Sheets("Duenos")
    Set wsV = Sheets("Veterinarios")

    lstcitas.Clear
    lstcitas.ColumnCount = 7
    lstcitas.ColumnWidths = "30;90;90;90;70;60;80"

    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        lstcitas.AddItem ws.Cells(i, 1).Value
        lstcitas.List(lstcitas.ListCount - 1, 1) = BuscarValor(ws.Cells(i, 2).Value, wsM, 2)
        lstcitas.List(lstcitas.ListCount - 1, 2) = BuscarValor(ws.Cells(i, 3).Value, wsD, 2)
        lstcitas.List(lstcitas.ListCount - 1, 3) = BuscarValor(ws.Cells(i, 4).Value, wsV, 2)
        lstcitas.List(lstcitas.ListCount - 1, 4) = ws.Cells(i, 5).Value
        lstcitas.List(lstcitas.ListCount - 1, 5) = ws.Cells(i, 6).Value
        lstcitas.List(lstcitas.ListCount - 1, 6) = ws.Cells(i, 8).Value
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
    txtfechacita.Text = ""
    txthoracita.Text = ""
    txtmotivo.Text = ""
    cmbestado.Value = "Pendiente"
    Call UserForm_Initialize
End Sub

Private Sub btnlimpiar_Click()
    cmbmascota.Value = ""
    cmbdueno.Value = ""
    cmbveterinario.Value = ""
    txtfechacita.Text = ""
    txthoracita.Text = ""
    txtmotivo.Text = ""
    cmbestado.Value = "Pendiente"
    Call UserForm_Initialize
End Sub

Private Sub lstcitas_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("Citas")

    filaSeleccionada = lstcitas.ListIndex + 2

    txtid.Value = ws.Cells(filaSeleccionada, 1).Value
    txtfechacita.Text = ws.Cells(filaSeleccionada, 5).Value
    txthoracita.Text = ws.Cells(filaSeleccionada, 6).Value
    txtmotivo.Text = ws.Cells(filaSeleccionada, 7).Value
    cmbestado.Value = ws.Cells(filaSeleccionada, 8).Value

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
    Set ws = Sheets("Citas")

    If lstcitas.ListIndex = -1 Then
        MsgBox "Selecciona una cita de la lista para modificar.", vbExclamation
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

    filaSeleccionada = lstcitas.ListIndex + 2

    ws.Cells(filaSeleccionada, 2).Value = idMascota
    ws.Cells(filaSeleccionada, 3).Value = idDueno
    ws.Cells(filaSeleccionada, 4).Value = idVet
    ws.Cells(filaSeleccionada, 5).Value = txtfechacita.Text
    ws.Cells(filaSeleccionada, 6).Value = txthoracita.Text
    ws.Cells(filaSeleccionada, 7).Value = txtmotivo.Text
    ws.Cells(filaSeleccionada, 8).Value = cmbestado.Value

    MsgBox "Cita modificada correctamente.", vbInformation

    Call CargarListBox
    Call btnlimpiar_Click
End Sub

Private Sub btneliminar_Click()
    Dim ws As Worksheet
    Dim filaSeleccionada As Long
    Set ws = Sheets("Citas")

    If lstcitas.ListIndex = -1 Then
        MsgBox "Selecciona una cita de la lista para eliminar.", "SELECCIONAR", vbExclamation
        Exit Sub
    End If

    If MsgBox("¿Seguro que deseas eliminar esta cita?", "ELIMINAR", vbYesNo + vbQuestion) = vbNo Then
        Exit Sub
    End If

    filaSeleccionada = lstcitas.ListIndex + 2
    ws.Rows(filaSeleccionada).Delete

    MsgBox "Cita eliminada correctamente.", vbInformation

    Call CargarListBox
    Call btnlimpiar_Click
End Sub

Private Sub btncapturar_Click()
    Dim fecha As String, hora As String, motivo As String

    fecha = InputBox("Ingresa la fecha de la cita (dd/mm/aaaa)", "FECHA")
    If fecha = "" Then Exit Sub
    txtfechacita.Text = fecha

    hora = InputBox("Ingresa la hora de la cita (hh:mm)", "HORA")
    txthoracita.Text = hora

    motivo = InputBox("Ingresa el motivo de la cita", "MOTIVO")
    txtmotivo.Text = motivo

    MsgBox "Ahora selecciona mascota, dueño, veterinario y estado, luego presiona GUARDAR.", vbInformation
End Sub
Private Function FechaValida(txt As String) As Boolean
    Dim d As Long, m As Long, a As Long
    FechaValida = False
    If Not txt Like "##/##/####" Then Exit Function
    d = CLng(Mid(txt, 1, 2))
    m = CLng(Mid(txt, 4, 2))
    a = CLng(Mid(txt, 7, 4))
    If m < 1 Or m > 12 Or a < 2000 Or a > 2100 Then Exit Function
    If d < 1 Or d > Day(DateSerial(a, m + 1, 0)) Then Exit Function
    FechaValida = True
End Function

Private Function HoraValida(txt As String) As Boolean
    HoraValida = False
    If Not txt Like "##:##" Then Exit Function
    If CLng(Left(txt, 2)) > 23 Then Exit Function
    If CLng(Right(txt, 2)) > 59 Then Exit Function
    HoraValida = True
End Function

Private Function SiguienteID(ws As Worksheet) As Long
    Dim i As Long, mx As Double
    For i = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If Val(ws.Cells(i, 1).Value) > mx Then mx = Val(ws.Cells(i, 1).Value)
    Next i
    SiguienteID = mx + 1
End Function
