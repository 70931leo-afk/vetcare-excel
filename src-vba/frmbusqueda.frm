VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmbusqueda 
   Caption         =   "CONTROL DE BUSQUEDA"
   ClientHeight    =   8355.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   15840
   OleObjectBlob   =   "frmbusqueda.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmbusqueda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim b, c, d, e, f, g, h, i As Variant

Private Sub btnsalir_Click()
Unload Me
End Sub

Private Sub UserForm_Initialize()
    cmbtabla.Clear
    cmbtabla.AddItem "Mascotas"
    cmbtabla.AddItem "Duenos"
    cmbtabla.AddItem "Veterinarios"
    cmbtabla.AddItem "Consultas"
    cmbtabla.AddItem "Citas"
    cmbtabla.AddItem "Vacunas"
End Sub

Private Sub btnbuscar_Click()

    If cmbtabla.ListIndex = -1 Then
        MsgBox "Selecciona en qué tabla quieres buscar.", vbExclamation
        Exit Sub
    End If

    If Trim(txtbusqueda.Text) = "" Then
        MsgBox "Escribe algo para buscar.", vbExclamation
        Exit Sub
    End If

    Dim ws As Worksheet
    Dim numCols As Integer
    Dim encabezados() As String

    Select Case cmbtabla.Value
        Case "Mascotas"
            Set ws = Sheets("mascotas")
            numCols = 9
            encabezados = Split("ID,Nombre,Especie,Raza,Sexo,FechaNac,Color,Peso,IDDueno", ",")

        Case "Duenos"
            Set ws = Sheets("Duenos")
            numCols = 6
            encabezados = Split("ID,Nombre,Telefono,ContactoEmergencia,Correo,Direccion", ",")

        Case "Veterinarios"
            Set ws = Sheets("Veterinarios")
            numCols = 5
            encabezados = Split("ID,Nombre,Especialidad,Telefono,Correo", ",")

        Case "Consultas"
            Set ws = Sheets("Consultas")
            numCols = 9
            encabezados = Split("ID,IDMascota,IDDueno,IDVet,Fecha,Motivo,Diagnostico,Tratamiento,Observaciones", ",")

        Case "Citas"
            Set ws = Sheets("Citas")
            numCols = 8
            encabezados = Split("ID,IDMascota,IDDueno,IDVet,Fecha,Hora,Motivo,Estado", ",")

        Case "Vacunas"
            Set ws = Sheets("vacunas")
            numCols = 6
            encabezados = Split("ID,Vacuna,Especie,Dosis,Frecuencia,Observaciones", ",")

    End Select

    lstresultados.Clear
    lstresultados.ColumnCount = numCols

    ' Agrega la fila de encabezados como primer renglón
    lstresultados.AddItem encabezados(0)
    Dim col As Integer
    For col = 1 To numCols - 1
        lstresultados.List(0, col) = encabezados(col)
    Next col

    ' Busca coincidencias en todas las filas y columnas
    Dim fila As Long, columna As Integer
    Dim encontrado As Boolean
    Dim ultimaFila As Long
    ultimaFila = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    Dim totalEncontrados As Long
    totalEncontrados = 0

    For fila = 2 To ultimaFila
        encontrado = False
        For columna = 1 To numCols
            If InStr(1, CStr(ws.Cells(fila, columna).Value), txtbusqueda.Text, vbTextCompare) > 0 Then
                encontrado = True
                Exit For
            End If
        Next columna

        If encontrado Then
            lstresultados.AddItem ws.Cells(fila, 1).Value
            For columna = 1 To numCols - 1
                lstresultados.List(lstresultados.ListCount - 1, columna) = ws.Cells(fila, columna + 1).Value
            Next columna
            totalEncontrados = totalEncontrados + 1
        End If
    Next fila

    If totalEncontrados = 0 Then
        MsgBox "No se encontraron resultados.", vbInformation
    End If

End Sub
