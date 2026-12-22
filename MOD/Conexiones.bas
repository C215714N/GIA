Attribute VB_Name = "Conexiones"
Sub Main()
''' Conexion con la Base de Datos
    Cn.CursorLocation = adUseClient
    Cn.Open DbCon
''' Formulario de Inicio de Sesion
    frmClave.Show
''' Carga los Datos de la Empresa - Control
    Control
    With rsControl
        .MoveFirst
        frmClave.Caption = frmClave.Caption & " - " & !empresa & " - " & !sucursal
    End With
End Sub

Sub Control()
    With rsControl
        If .State = 1 Then .Close
        .Open "SELECT * FROM Control", Cn, adOpenDynamic, adLockPessimistic
    End With
End Sub

Sub Suscripciones()
    With rsSuscripciones
        If .State = 1 Then .Close
        .Open "SELECT * FROM Suscripciones", Cn, adOpenStatic, adLockReadOnly
    End With
End Sub

Sub Verificaciones()
    With rsVerificaciones
        If .State = 1 Then .Close
        .Open "SELECT * FROM Verificaciones", Cn, adOpenStatic, adLockReadOnly
    End With
End Sub

Sub Capacitaciones()
    With rsCapacitaciones
        If .State = 1 Then .Close
        .Open "SELECT capacitacion FROM Capacitacion ORDER BY capacitacion", Cn, adOpenStatic, adLockReadOnly
    End With
End Sub

Public Sub Equipos()
    With rsEquipos
        If .State = 1 Then .Close
        .Open "SELECT * FROM equipos", Cn, adOpenStatic, adLockReadOnly
        .MoveFirst
    End With
End Sub

Sub Personal()
    With rsPersonal
        If .State = 1 Then .Close
        .Open "SELECT * FROM Personal", Cn, adOpenStatic, adLockReadOnly
    End With
End Sub

Sub Asistente()
    With rsPersonal
        If .State = 1 Then .Close
        .Open "SELECT NyA as [Personal], Cargo FROM Personal WHERE Cargo='Asistente' ORDER BY nya", Cn, adOpenStatic, adLockReadOnly
    End With
End Sub

Sub Cargos()
    With rsCargos
        If .State = 1 Then .Close
        .Open "SELECT * FROM Cargos", Cn, adOpenStatic, adLockReadOnly
    End With
End Sub

Sub PlanDePago()
    With rsPlanDePago
        If .State = 1 Then .Close
        .Open "SELECT * FROM PlanDePago", Cn, adOpenStatic, adLockReadOnly
    End With
End Sub

Sub Cuentas()
    With rsCuentas
        If .State = 1 Then .Close
        .Open "SELECT * FROM cuentas ORDER BY cuenta", Cn, adOpenStatic, adLockReadOnly
    End With
End Sub

Sub Contabilidad()
    With rsContabilidad
        If .State = 1 Then .Close
        .Open "SELECT * FROM contabilidad", Cn, adOpenStatic, adLockReadOnly
    End With
End Sub

Sub ContabilidadTemp()
    With rsContabilidadTemp
        If .State = 1 Then .Close
        .Open "SELECT * FROM ContabilidadTemp", Cn, adOpenStatic, adLockReadOnly
    End With
End Sub

Sub AnalisisDeCuota()
    With rsAnalisisDeCuenta
        If .State = 1 Then .Close
        .Open "SELECT nrocuota AS [N°], fechavto AS [Vencimiento], tipodepago AS [Pago], " & _
              "deuda AS [Deuda], observaciones, codalumno AS [Codigo], nya AS [Alumno] " & _
              "FROM PlanDePago WHERE codalumno=" & CodAlumno & " ORDER BY nrocuota", _
              Cn, adOpenStatic, adLockReadOnly
    End With
End Sub

Sub Historico()
    With rsHistorico
        If .State = 1 Then .Close
        .Open "SELECT Nrocuota AS [N°], nrofactura AS [Recibo], fecha AS [Fecha], debe AS [Monto] " & _
              "FROM contabilidad WHERE codalumno=" & CodAlumno & " ORDER BY Nrocuota, fecha", _
              Cn, adOpenStatic, adLockReadOnly
    End With
End Sub

Sub Marcar(Optional ByVal pCodAlumno As Long = -1)
    With rsMarcar
        If .State = 1 Then .Close
        If pCodAlumno >= 0 Then
            ' Filtra por alumno específico (solo lectura, usado en frmAnalisisDeCuotas)
            .Open "SELECT * FROM marcas WHERE codalumno=" & pCodAlumno & " ORDER BY codalumno", Cn, adOpenStatic, adLockReadOnly
        Else
            ' Carga todas las marcas con cursores de escritura (usado en frmClave para AddNew/Update)
            .Open "SELECT * FROM marcas ORDER BY codalumno", Cn, adOpenDynamic, adLockPessimistic
        End If
        .MoveFirst
    End With
End Sub

Sub Cobranza()
    With rsCobranza
        If .State = 1 Then .Close
        .Open "SELECT * FROM PlanDePago WHERE codalumno=" & CodAlumno, Cn, adOpenStatic, adLockReadOnly
    End With
End Sub
Public Sub Localidades()
    With rsLocalidades
        If .State = 1 Then .Close
        .Open "SELECT * FROM Localidad ORDER BY localidad", Cn, adOpenDynamic, adLockPessimistic
    End With
End Sub

Sub HighLevelAccess()

With frmAnalisisDeCuotas
    If Usuario = "c215714n" Or Usuario = "ADMINISTRACION" Or Usuario = "administracion" Or Usuario = "COBRANZA" Or Usuario = "cobranza" Then
        .cmdBaja.Enabled = True
        .cmdReingresar.Enabled = True
        .cmdEditar.Enabled = True
        .cmdEgresado.Enabled = True
    Else
        .cmdBaja.Enabled = False
        .cmdReingresar.Enabled = False
        .cmdEditar.Enabled = False
        .cmdEgresado.Enabled = False
    End If
End With
End Sub

Sub Centrar(frm As Form)
    frm.Top = (MDI.Height - frm.Height) \ 4 - 500
    frm.Left = (MDI.Width - frm.Width) \ 2
End Sub

'================================================================================
' OPTIMIZACION: crea indices en las tablas mas grandes para acelerar consultas.
' Ejecutar UNA sola vez (por ejemplo desde un boton de utilidad o la ventana
' de depuracion) sobre la base de datos productiva.
'================================================================================
Public Sub CrearIndices()
    Dim sql As String
    On Error Resume Next ' se ignora "ya existe" si se vuelve a ejecutar
    With Cn
        ' Contabilidad - consultas de saldos y detalle
        sql = "CREATE INDEX IX_Contabilidad_Cuenta_Fecha ON Contabilidad (Cuenta, Fecha);": .Execute sql
        sql = "CREATE INDEX IX_Contabilidad_Fecha        ON Contabilidad (Fecha);":          .Execute sql
        sql = "CREATE INDEX IX_Contabilidad_Cuenta       ON Contabilidad (Cuenta);":         .Execute sql
        sql = "CREATE INDEX IX_Contabilidad_CodAlumno    ON Contabilidad (CodAlumno);":      .Execute sql
        ' Cuentas
        sql = "CREATE INDEX IX_Cuentas_Cuenta            ON Cuentas (Cuenta);":              .Execute sql
        ' Verificaciones - busqueda de alumnos por codigo, dni y nombre
        sql = "CREATE INDEX IX_Verificaciones_CodAlumno  ON Verificaciones (CodAlumno);":    .Execute sql
        sql = "CREATE INDEX IX_Verificaciones_DNI        ON Verificaciones (DNI);":          .Execute sql
        sql = "CREATE INDEX IX_Verificaciones_NyA        ON Verificaciones (NyA);":          .Execute sql
        ' Suscripciones - busqueda de alumnos por dni y nombre
        sql = "CREATE INDEX IX_Suscripciones_DNI         ON Suscripciones (DNI);":           .Execute sql
        sql = "CREATE INDEX IX_Suscripciones_NyA         ON Suscripciones (NyA);":           .Execute sql
        ' PlanDePago - cuotas por alumno
        sql = "CREATE INDEX IX_PlanDePago_CodAlumno      ON PlanDePago (CodAlumno);":        .Execute sql
        ' Marcas - gestion por alumno
        sql = "CREATE INDEX IX_Marcas_CodAlumno          ON Marcas (CodAlumno);":            .Execute sql
    End With
    On Error GoTo 0
    MsgBox "Indices creados/verificados en Contabilidad, Cuentas, Verificaciones, Suscripciones, PlanDePago y Marcas.", vbInformation, "Optimizacion de consultas"
End Sub

Sub continue(keyAscii As Integer)
    If keyAscii = 13 Then SendKeys "{TAB}"
End Sub

Sub ErrCode(Err)
    Select Case Err.Number
    Case 3021, 20, 0
        continue 10
        Exit Sub
    Case Else
        MsgBox ("Se ha producido un error" & Chr(13) & "Codigo de error: " & Err.Number & Chr(13) & "Descripción: " & Err.Description)
    End Select
End Sub
