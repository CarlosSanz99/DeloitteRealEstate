Attribute VB_Name = "InventarioLibro"
'==============================================================================
' INVENTARIO ESTRUCTURAL Y SEGURO DE UN LIBRO EXCEL  (solo lectura)
'
' Uso:  ejecutar la macro  InventarioEstructura  y elegir la COPIA del libro.
'
' Abre el libro en modo solo lectura, sin actualizar vinculos ni recalcular,
' y crea un libro NUEVO con estas hojas:
'   LEEME, Hojas, Dependencias, Hallazgos, Patrones, Objetos, PowerQuery
'
' NO copia valores de celdas. Los textos entre comillas de las formulas se
' sustituyen por <txt> y las rutas o URL se reducen al nombre del archivo.
' El libro original no se modifica ni se guarda.
'
' Requisitos: Excel para Windows (2016, 2019, 2021 o Microsoft 365).
'==============================================================================
Option Explicit

Private Const MAX_POR_TIPO As Long = 60       ' hallazgos listados por hoja y tipo
Private Const TOP_PATRONES As Long = 40       ' patrones listados por hoja
Private Const MAX_CELDAS As Double = 6000000  ' celdas analizadas por hoja como maximo
Private Const BLOQUE_CELDAS As Long = 200000  ' celdas leidas de una vez (memoria)
Private Const NCOLS As Long = 34              ' columnas de la hoja "Hojas"

Private gAlias As Object        ' hoja real -> etiqueta (nombre o H01...)
Private gHojas As Object        ' hoja real -> indice
Private gTablaHoja As Object    ' tabla -> hoja real
Private gNombreHojas As Object  ' nombre definido -> hojas reales (separadas por Tab)
Private gDeps As Object         ' hoja & Tab & destino -> celdas
Private gCap As Object          ' hoja & Tab & tipo -> numero de hallazgos
Private gHall As Collection     ' Array(severidad, hoja, rango, tipo, detalle)
Private gPatrones As Collection ' Array(hoja, celdas, patron, celda)
Private gNombres As Collection  ' Array(nombre, ambito, oculto, refiere_a, roto)
Private gTablas As Collection   ' Array(hoja, tabla, rango, n_columnas, columnas)
Private gPivots As Collection   ' Array(hoja, tabla dinamica, ubicacion, origen)
Private gUsarAlias As Boolean

Private reTxt As Object, reURL As Object
Private reSheetQ As Object, reSheetU As Object, reExtU As Object
Private reTabla As Object, reToken As Object
Private reRef As Object, reRango As Object, reBr As Object, reNum As Object
Private reVol As Object, reIfErr As Object, reColEntera As Object, reFilaEntera As Object
Private reRutaWin As Object, reRutaQ As Object

'------------------------------------------------------------------------------
Public Sub InventarioEstructura()
    Dim ruta As Variant, wb As Workbook, outWb As Workbook
    Dim usarAlias As Boolean, calcPrev As Long, linksPrev As Boolean, t0 As Single
    Dim segPrev As Long, nombreArchivo As String, abierto As Workbook
    Dim sh As Object, i As Long, n As Long, lo As Object
    Dim filas() As Variant

    ruta = Application.GetOpenFilename( _
        "Libros de Excel (*.xlsx;*.xlsm;*.xlsb;*.xls),*.xlsx;*.xlsm;*.xlsb;*.xls", , _
        "Elige la COPIA del libro que quieres inventariar")
    If VarType(ruta) = vbBoolean Then Exit Sub

    nombreArchivo = Mid$(CStr(ruta), InStrRev(CStr(ruta), Application.PathSeparator) + 1)
    For Each abierto In Workbooks
        If StrComp(abierto.Name, nombreArchivo, vbTextCompare) = 0 Then
            MsgBox "Ya hay un libro abierto con el nombre " & nombreArchivo & "." & vbCrLf & _
                "Cierralo y vuelve a ejecutar la macro.", vbExclamation, "Inventario del libro"
            Exit Sub
        End If
    Next abierto

    If Not RegexDisponible() Then
        MsgBox "Este Excel no permite usar expresiones regulares (VBScript.RegExp)." & vbCrLf & _
            "Haz una captura de este mensaje y compartela.", vbExclamation, "Inventario del libro"
        Exit Sub
    End If

    usarAlias = (MsgBox("Sustituir los nombres de las hojas por H01, H02, H03...?" & vbCrLf & vbCrLf & _
        "Recomendado si alguna hoja lleva nombres de personas o de empresas." & vbCrLf & _
        "La tabla de equivalencias quedara en un libro aparte que NO debes compartir.", _
        vbYesNo + vbQuestion, "Inventario del libro") = vbYes)

    t0 = Timer
    gUsarAlias = usarAlias
    calcPrev = Application.Calculation
    linksPrev = Application.AskToUpdateLinks
    segPrev = Application.AutomationSecurity
    On Error GoTo Fallo
    Application.EnableCancelKey = xlErrorHandler   ' Esc cancela de forma ordenada
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.AskToUpdateLinks = False
    Application.Calculation = xlCalculationManual
    Application.AutomationSecurity = 3             ' msoAutomationSecurityForceDisable: no ejecuta macros del libro analizado

    IniciarRegex
    Set gAlias = NuevoDic(True): Set gHojas = NuevoDic(True)
    Set gTablaHoja = NuevoDic(True): Set gNombreHojas = NuevoDic(True)
    Set gDeps = NuevoDic(False): Set gCap = NuevoDic(False)
    Set gHall = New Collection: Set gPatrones = New Collection
    Set gNombres = New Collection: Set gTablas = New Collection: Set gPivots = New Collection

    Application.StatusBar = "Abriendo el libro en solo lectura..."
    Set wb = Workbooks.Open(Filename:=CStr(ruta), UpdateLinks:=0, ReadOnly:=True, _
                            AddToMru:=False, Notify:=False)

    n = wb.Sheets.Count
    For i = 1 To n
        Set sh = wb.Sheets(i)
        gHojas(sh.Name) = sh.Name   ' nombre exacto (la busqueda ignora mayusculas)
        If usarAlias Then gAlias(sh.Name) = "H" & Format(i, "00") Else gAlias(sh.Name) = sh.Name
    Next i
    For i = 1 To n
        Set sh = wb.Sheets(i)
        If TypeName(sh) = "Worksheet" Then
            For Each lo In sh.ListObjects
                gTablaHoja(lo.Name) = sh.Name
            Next lo
        End If
    Next i
    CargarNombres wb

    ReDim filas(1 To n, 1 To NCOLS)
    For i = 1 To n
        Set sh = wb.Sheets(i)
        Application.StatusBar = "Analizando hoja " & i & " de " & n & "..."
        DoEvents
        If TypeName(sh) = "Worksheet" Then
            AnalizarHoja sh, i, filas
        Else
            filas(i, 1) = i: filas(i, 2) = gAlias(sh.Name): filas(i, 3) = TextoVisible(sh.Visible)
            filas(i, 4) = "(hoja de grafico u otra)"
        End If
    Next i
    CerrarDependencias wb, filas

    Application.StatusBar = "Escribiendo el inventario..."
    Set outWb = EscribirSalida(wb, filas, usarAlias, Timer - t0)
    wb.Close SaveChanges:=False
    Set wb = Nothing
    If usarAlias Then EscribirEquivalencias

    Restaurar calcPrev, linksPrev, segPrev
    outWb.Activate
    outWb.Worksheets("LEEME").Activate
    MsgBox "Inventario terminado en " & Format(Timer - t0, "0") & " segundos." & vbCrLf & vbCrLf & _
        "1. Revisa el libro nuevo (empieza por la hoja LEEME)." & vbCrLf & _
        "2. Completa las columnas amarillas de la hoja Hojas." & vbCrLf & _
        "3. Guardalo como Inventario_estructura.xlsx y compartelo.", vbInformation, "Inventario del libro"
    Exit Sub

Fallo:
    Dim msg As String
    If Err.Number = 18 Then
        msg = "Cancelado con la tecla Esc."
    Else
        msg = "Error " & Err.Number & ": " & Err.Description
    End If
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Restaurar calcPrev, linksPrev, segPrev
    MsgBox "No se pudo completar el inventario." & vbCrLf & msg & vbCrLf & vbCrLf & _
        "Haz una captura de este mensaje y compartela.", vbExclamation, "Inventario del libro"
End Sub

Private Sub Restaurar(ByVal calcPrev As Long, ByVal linksPrev As Boolean, ByVal segPrev As Long)
    On Error Resume Next
    Application.AutomationSecurity = segPrev
    Application.EnableCancelKey = xlInterrupt
    Application.Calculation = calcPrev
    Application.AskToUpdateLinks = linksPrev
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
End Sub

'------------------------------------------------------------------------------
' Analisis de una hoja
'------------------------------------------------------------------------------
Private Sub AnalizarHoja(ws As Object, ByVal idx As Long, ByRef filas() As Variant)
    Dim hoja As String, etq As String, f As Object, ur As Object, rg As Object
    Dim lastR As Long, lastC As Long, urLast As Long
    Dim fa As Variant, va As Variant, pid() As Long
    Dim r As Long, c As Long, s As String, p As String, k As Long
    Dim r0 As Long, r1 As Long, rr As Long, filasBloque As Long
    Dim pats As Object, patN() As Long, patCelda() As String, patTxt() As String, nPat As Long
    Dim nForm As Long, nNum As Long, nTxt As Long, nErr As Long
    Dim hojasRef As Object, exts As Object, key As Variant, nums As String

    hoja = ws.Name: etq = gAlias(hoja)
    filas(idx, 1) = idx: filas(idx, 2) = etq: filas(idx, 3) = TextoVisible(ws.Visible)
    Set ur = ws.UsedRange
    filas(idx, 4) = ur.Address(False, False)
    filas(idx, 16) = IIf(ws.ProtectContents, "si", "")
    filas(idx, 19) = ws.ChartObjects.Count
    filas(idx, 17) = TablasDeHoja(ws, etq)
    filas(idx, 18) = PivotsDeHoja(ws, etq)
    filas(idx, 15) = ContarFormatosCondicionales(ws)
    filas(idx, 14) = ContarValidaciones(ws)

    Set f = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, _
                          SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    If f Is Nothing Then
        filas(idx, 5) = 0: filas(idx, 7) = 0: filas(idx, 8) = 0: filas(idx, 9) = 0
        filas(idx, 10) = 0: filas(idx, 11) = 0: filas(idx, 12) = 0: filas(idx, 13) = 0
        Exit Sub
    End If
    lastR = f.Row
    Set f = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, _
                          SearchOrder:=xlByColumns, SearchDirection:=xlPrevious, MatchCase:=False)
    lastC = f.Column
    filas(idx, 5) = lastR
    filas(idx, 6) = ColLetra(lastC)

    urLast = ur.Row + ur.Rows.Count - 1
    If urLast - lastR > 1000 And urLast > 2 * lastR Then
        Emitir "Media", hoja, ur.Address(False, False), "Rango usado inflado", _
            "Rango declarado hasta la fila " & Format(urLast, "#,##0") & "; contenido real hasta la fila " & _
            Format(lastR, "#,##0") & ". Filas vacias con formato que inflan el archivo."
    End If
    If CDbl(lastR) * CDbl(lastC) > MAX_CELDAS Then
        Emitir "Info", hoja, "", "Hoja analizada en parte", "Contenido hasta la fila " & lastR & _
            "; se analizan las primeras " & Int(MAX_CELDAS / lastC) & " filas por memoria."
        lastR = Int(MAX_CELDAS / lastC)
    End If

    ' filas y columnas ocultas dentro del contenido
    filas(idx, 12) = ContarOcultas(ws, lastR, True)
    filas(idx, 13) = ContarOcultas(ws, lastC, False)

    ' lectura por bloques: formulas en R1C1 y valores guardados (sin recalcular)
    ReDim pid(1 To lastR, 1 To lastC)
    Set pats = NuevoDic(False)
    nPat = 0
    ReDim patN(1 To 64): ReDim patCelda(1 To 64): ReDim patTxt(1 To 64)
    filasBloque = Int(BLOQUE_CELDAS / lastC)
    If filasBloque < 1 Then filasBloque = 1

    For r0 = 1 To lastR Step filasBloque
        r1 = r0 + filasBloque - 1
        If r1 > lastR Then r1 = lastR
        Set rg = ws.Range(ws.Cells(r0, 1), ws.Cells(r1, lastC))
        If r1 = r0 And lastC = 1 Then
            ReDim fa(1 To 1, 1 To 1): ReDim va(1 To 1, 1 To 1)
            fa(1, 1) = rg.FormulaR1C1: va(1, 1) = rg.Value2
        Else
            fa = rg.FormulaR1C1
            va = rg.Value2
        End If
        For r = r0 To r1
            rr = r - r0 + 1
            For c = 1 To lastC
                s = CStr(fa(rr, c))
                If Len(s) > 0 Then
                    If Left$(s, 1) = "=" Then
                        nForm = nForm + 1
                        If InStr(s, """") > 0 Then p = reTxt.Replace(s, "<txt>") Else p = s
                        If pats.Exists(p) Then
                            k = pats(p)
                        Else
                            nPat = nPat + 1
                            If nPat > UBound(patN) Then
                                ReDim Preserve patN(1 To nPat * 2)
                                ReDim Preserve patCelda(1 To nPat * 2)
                                ReDim Preserve patTxt(1 To nPat * 2)
                            End If
                            k = nPat
                            pats.Add p, k
                            patTxt(k) = p
                            patCelda(k) = ColLetra(c) & r
                        End If
                        patN(k) = patN(k) + 1
                        pid(r, c) = k
                        If VarType(va(rr, c)) = vbError Then
                            nErr = nErr + 1
                            EmitirError hoja, ColLetra(c) & r, va(rr, c), "formula"
                        End If
                    Else
                        Select Case VarType(va(rr, c))
                            Case vbDouble, vbCurrency, vbDate, vbInteger, vbLong, vbSingle, vbDecimal
                                nNum = nNum + 1: pid(r, c) = -1
                            Case vbError
                                nErr = nErr + 1: pid(r, c) = -3
                                EmitirError hoja, ColLetra(c) & r, va(rr, c), "valor fijo"
                            Case Else
                                nTxt = nTxt + 1: pid(r, c) = -2
                        End Select
                    End If
                End If
            Next c
            If (r Mod 2000) = 0 Then
                Application.StatusBar = "Analizando " & etq & ": fila " & r & " de " & lastR
                DoEvents
            End If
        Next r
        fa = Empty: va = Empty
    Next r0

    filas(idx, 7) = nForm: filas(idx, 8) = nPat: filas(idx, 9) = nNum
    filas(idx, 10) = nTxt: filas(idx, 11) = nErr

    ' problemas a nivel de patron + dependencias
    For k = 1 To nPat
        p = patTxt(k)
        Set hojasRef = NuevoDic(True): Set exts = NuevoDic(True)
        ExtraerRefs p, hojasRef, exts
        For Each key In hojasRef.Keys
            If StrComp(CStr(key), hoja, vbTextCompare) <> 0 Then SumarDep hoja, CStr(key), patN(k)
        Next key
        For Each key In exts.Keys
            SumarDep hoja, "[externo] " & CStr(key), patN(k)
        Next key
        If InStr(1, p, "#REF!", vbTextCompare) > 0 Then _
            Emitir "Alta", hoja, patCelda(k), "Referencia rota #REF!", patN(k) & " celdas con este patron. Ej.: " & Mostrar(p)
        If exts.Count > 0 Then _
            Emitir "Alta", hoja, patCelda(k), "Vinculo a libro externo", Unir(exts) & " - " & patN(k) & " celdas. Ej.: " & Mostrar(p)
        If reVol.Test(p) Then _
            Emitir "Media", hoja, patCelda(k), "Funcion volatil", patN(k) & " celdas; oculta dependencias y recalcula siempre. Ej.: " & Mostrar(p)
        If reIfErr.Test(p) Then _
            Emitir "Media", hoja, patCelda(k), "IFERROR/IFNA", patN(k) & " celdas; puede ocultar errores reales (claves que no cruzan). Ej.: " & Mostrar(p)
        nums = NumerosIncrustados(p)
        If Len(nums) > 0 Then _
            Emitir SeveridadNumeros(nums), hoja, patCelda(k), "Constante incrustada", "Numeros " & nums & " - " & patN(k) & " celdas. Ej.: " & Mostrar(p)
        If reColEntera.Test(p) Or reFilaEntera.Test(p) Then _
            Emitir "Baja", hoja, patCelda(k), "Columna/fila completa", patN(k) & " celdas; lentitud y riesgo de sumar filas ajenas. Ej.: " & Mostrar(p)
    Next k

    GuardarTopPatrones etq, nPat, patN, patTxt, patCelda
    BuscarDistintas hoja, pid, patTxt, lastR, lastC, True
    BuscarDistintas hoja, pid, patTxt, lastR, lastC, False
    BuscarPegados hoja, pid, lastR, lastC
End Sub

' Formulas distintas a la dominante en una columna (porColumna) o en una fila
Private Sub BuscarDistintas(ByVal hoja As String, pid() As Long, patTxt() As String, _
                            ByVal lastR As Long, ByVal lastC As Long, ByVal porColumna As Boolean)
    Dim a As Long, b As Long, nA As Long, nB As Long, v As Long, tot As Long
    Dim cnt As Object, key As Variant, dom As Long, domN As Long
    Dim ini As Long, fin As Long, runPid As Long, eje As String
    If porColumna Then
        nA = lastC: nB = lastR: eje = "columna"
    Else
        nA = lastR: nB = lastC: eje = "fila"
    End If
    For a = 1 To nA
        tot = 0
        For b = 1 To nB
            If porColumna Then v = pid(b, a) Else v = pid(a, b)
            If v > 0 Then tot = tot + 1
        Next b
        If tot >= 5 Then
            Set cnt = NuevoDic(False)
            For b = 1 To nB
                If porColumna Then v = pid(b, a) Else v = pid(a, b)
                If v > 0 Then cnt(v) = cnt(v) + 1
            Next b
            domN = 0: dom = 0
            For Each key In cnt.Keys
                If cnt(key) > domN Then
                    domN = cnt(key): dom = key
                End If
            Next key
            If domN < tot And domN / tot >= 0.6 Then
                ini = 0: fin = 0: runPid = 0
                For b = 1 To nB
                    If porColumna Then v = pid(b, a) Else v = pid(a, b)
                    If v > 0 And v <> dom Then
                        If ini > 0 And v = runPid And b = fin + 1 Then
                            fin = b
                        Else
                            If ini > 0 Then EmitirDistinta hoja, eje, a, ini, fin, porColumna, domN, tot, patTxt(dom), patTxt(runPid)
                            ini = b: fin = b: runPid = v
                        End If
                    End If
                Next b
                If ini > 0 Then EmitirDistinta hoja, eje, a, ini, fin, porColumna, domN, tot, patTxt(dom), patTxt(runPid)
            End If
        End If
    Next a
End Sub

Private Sub EmitirDistinta(ByVal hoja As String, ByVal eje As String, ByVal a As Long, ByVal ini As Long, _
                           ByVal fin As Long, ByVal porColumna As Boolean, ByVal domN As Long, ByVal tot As Long, _
                           ByVal pDom As String, ByVal pDist As String)
    Dim rango As String
    If porColumna Then
        rango = ColLetra(a) & ini
        If fin > ini Then rango = rango & ":" & ColLetra(a) & fin
    Else
        rango = ColLetra(ini) & a
        If fin > ini Then rango = rango & ":" & ColLetra(fin) & a
    End If
    Emitir "Media", hoja, rango, "Formula distinta en la " & eje, _
        "Dominante (" & domN & "/" & tot & "): " & Mostrar(pDom) & " | Distinta: " & Mostrar(pDist)
End Sub

' Constantes numericas en medio de una columna de formulas (posible valor pegado)
Private Sub BuscarPegados(ByVal hoja As String, pid() As Long, ByVal lastR As Long, ByVal lastC As Long)
    Dim c As Long, r As Long, fIni As Long, fFin As Long, nF As Long, nIn As Long, ini As Long, fin As Long
    For c = 1 To lastC
        fIni = 0: fFin = 0: nF = 0
        For r = 1 To lastR
            If pid(r, c) > 0 Then
                If fIni = 0 Then fIni = r
                fFin = r: nF = nF + 1
            End If
        Next r
        If nF >= 5 Then
            nIn = 0
            For r = fIni + 1 To fFin - 1
                If pid(r, c) = -1 Then nIn = nIn + 1
            Next r
            If nIn > 0 Then
                If nF / (nF + nIn) >= 0.8 Then
                    ini = 0: fin = 0
                    For r = fIni + 1 To fFin - 1
                        If pid(r, c) = -1 Then
                            If ini > 0 And r = fin + 1 Then
                                fin = r
                            Else
                                EmitirPegado hoja, c, ini, fin, nF
                                ini = r: fin = r
                            End If
                        End If
                    Next r
                    EmitirPegado hoja, c, ini, fin, nF
                End If
            End If
        End If
    Next c
End Sub

Private Sub EmitirPegado(ByVal hoja As String, ByVal c As Long, ByVal ini As Long, ByVal fin As Long, ByVal nF As Long)
    Dim rango As String
    If ini = 0 Then Exit Sub
    rango = ColLetra(c) & ini
    If fin > ini Then rango = rango & ":" & ColLetra(c) & fin
    Emitir "Alta", hoja, rango, "Valor fijo entre formulas", _
        "Constante numerica en una columna donde " & nF & " celdas son formula: posible valor pegado sobre formula"
End Sub

'------------------------------------------------------------------------------
' Referencias dentro de una formula
'------------------------------------------------------------------------------
Private Sub ExtraerRefs(ByVal p As String, hojasRef As Object, exts As Object)
    Dim m As Object, nm As String, b As Long, e As Long, partes As Variant, j As Long
    For Each m In reSheetQ.Execute(p)
        nm = Replace(m.SubMatches(0), "''", "'")
        b = InStr(nm, "[")
        If b > 0 Then
            e = InStr(b, nm, "]")
            If e > b Then exts(Mid$(nm, b + 1, e - b - 1)) = 1 Else exts(NombreArchivo(nm)) = 1
        Else
            partes = Split(nm, ":")
            For j = LBound(partes) To UBound(partes)
                If gHojas.Exists(partes(j)) Then hojasRef(gHojas(partes(j))) = 1
            Next j
        End If
    Next m
    For Each m In reExtU.Execute(p)
        exts(m.SubMatches(0)) = 1
    Next m
    For Each m In reSheetU.Execute(p)
        nm = m.SubMatches(1)
        If gHojas.Exists(nm) Then hojasRef(gHojas(nm)) = 1
    Next m
    For Each m In reTabla.Execute(p)
        nm = m.SubMatches(0)
        If gTablaHoja.Exists(nm) Then hojasRef(gTablaHoja(nm)) = 1
    Next m
    For Each m In reToken.Execute(p)
        nm = m.Value
        If gNombreHojas.Exists(nm) Then
            partes = Split(gNombreHojas(nm), vbTab)
            For j = LBound(partes) To UBound(partes)
                If Len(partes(j)) > 0 Then hojasRef(partes(j)) = 1
            Next j
        End If
    Next m
End Sub

Private Function NumerosIncrustados(ByVal p As String) As String
    Dim t As String, m As Object, v As String, res As String
    t = reSheetQ.Replace(p, " ")
    t = reExtU.Replace(t, " ")
    t = reSheetU.Replace(t, "$1 ")
    t = reRef.Replace(t, " ")
    t = reRango.Replace(t, " ")
    t = reBr.Replace(t, " ")
    For Each m In reNum.Execute(t)
        v = m.SubMatches(1)
        If v <> "0" And v <> "1" Then
            If InStr(", " & res & ",", ", " & v & ",") = 0 Then
                If Len(res) > 0 Then res = res & ", "
                res = res & v
            End If
        End If
    Next m
    NumerosIncrustados = res
End Function

Private Function SeveridadNumeros(ByVal nums As String) As String
    Dim partes As Variant, j As Long, x As Double
    SeveridadNumeros = "Baja"
    partes = Split(nums, ", ")
    For j = LBound(partes) To UBound(partes)
        x = Val(partes(j))
        If x <> 100 And x <> 365 And x <> 366 And x <> 1000 Then
            If x <> Int(x) Or Abs(x) >= 100 Then
                SeveridadNumeros = "Media"
                Exit Function
            End If
        End If
    Next j
End Function

'------------------------------------------------------------------------------
' Objetos del libro
'------------------------------------------------------------------------------
Private Sub CargarNombres(wb As Workbook)
    Dim nm As Object, ref As String, nombre As String, ambito As String, oculto As String
    Dim hojasRef As Object, exts As Object, key As Variant, lista As String, pos As Long
    On Error Resume Next
    For Each nm In wb.Names
        ref = "": ref = nm.RefersTo
        nombre = nm.Name
        If Left$(nombre, 6) = "_xlfn." Then GoTo Siguiente
        ambito = "Libro"
        If TypeName(nm.Parent) = "Worksheet" Then ambito = gAlias(nm.Parent.Name)
        pos = InStr(nombre, "!")
        If pos > 0 Then nombre = Mid$(nombre, pos + 1)
        oculto = IIf(nm.Visible, "", "si")
        Set hojasRef = NuevoDic(True): Set exts = NuevoDic(True)
        ExtraerRefs ref, hojasRef, exts
        lista = ""
        For Each key In hojasRef.Keys
            lista = lista & CStr(key) & vbTab
        Next key
        If gNombreHojas.Exists(nombre) Then
            gNombreHojas(nombre) = gNombreHojas(nombre) & lista
        Else
            gNombreHojas(nombre) = lista
        End If
        gNombres.Add Array(nombre, ambito, oculto, "'" & Mostrar(Enmascarar(ref)), _
                           IIf(InStr(1, ref, "#REF!", vbTextCompare) > 0, "si", ""))
Siguiente:
    Next nm
End Sub

Private Function TablasDeHoja(ws As Object, ByVal etq As String) As String
    Dim lo As Object, cols As String, j As Long, res As String
    On Error Resume Next
    For Each lo In ws.ListObjects
        cols = ""
        For j = 1 To lo.ListColumns.Count
            If j > 1 Then cols = cols & " | "
            cols = cols & lo.ListColumns(j).Name
        Next j
        gTablas.Add Array(etq, lo.Name, lo.Range.Address(False, False), lo.ListColumns.Count, "'" & Corta(cols))
        If Len(res) > 0 Then res = res & ", "
        res = res & lo.Name
    Next lo
    TablasDeHoja = res
End Function

Private Function PivotsDeHoja(ws As Object, ByVal etq As String) As String
    Dim pt As Object, src As String, ubic As String, res As String
    Dim hojasRef As Object, exts As Object, key As Variant
    On Error Resume Next
    For Each pt In ws.PivotTables
        src = "": src = CStr(pt.SourceData)
        ubic = "": ubic = pt.TableRange1.Address(False, False)
        If Len(src) > 0 Then
            Set hojasRef = NuevoDic(True): Set exts = NuevoDic(True)
            ExtraerRefs "=" & src, hojasRef, exts
            If gTablaHoja.Exists(src) Then hojasRef(gTablaHoja(src)) = 1
            For Each key In hojasRef.Keys
                If StrComp(CStr(key), ws.Name, vbTextCompare) <> 0 Then SumarDep ws.Name, CStr(key), 1
            Next key
            For Each key In exts.Keys
                SumarDep ws.Name, "[externo] " & CStr(key), 1
            Next key
        Else
            src = "(origen externo o modelo de datos)"
        End If
        gPivots.Add Array(etq, pt.Name, ubic, "'" & Mostrar(Enmascarar(src)))
        If Len(res) > 0 Then res = res & ", "
        res = res & pt.Name
    Next pt
    PivotsDeHoja = res
End Function

Private Function ContarValidaciones(ws As Object) As Long
    On Error Resume Next
    ContarValidaciones = 0
    ContarValidaciones = ws.Cells.SpecialCells(xlCellTypeAllValidation).Count
End Function

Private Function ContarFormatosCondicionales(ws As Object) As Long
    On Error Resume Next
    ContarFormatosCondicionales = 0
    ContarFormatosCondicionales = ws.Cells.FormatConditions.Count
End Function

' Filas (o columnas) ocultas entre la 1 y la ultima con contenido
Private Function ContarOcultas(ws As Object, ByVal ultimo As Long, ByVal esFila As Boolean) As Variant
    Dim i As Long, n As Long
    On Error GoTo NoSe
    For i = 1 To ultimo
        If esFila Then
            If ws.Rows(i).Hidden Then n = n + 1
        Else
            If ws.Columns(i).Hidden Then n = n + 1
        End If
    Next i
    ContarOcultas = n
    Exit Function
NoSe:
    ContarOcultas = "?"
End Function

Private Sub CerrarDependencias(wb As Workbook, ByRef filas() As Variant)
    Dim key As Variant, partes As Variant, i As Long, desde As String, hasta As String
    Dim leeDe As Object, leidaPor As Object, exts As Object, h As String
    Set leeDe = NuevoDic(True): Set leidaPor = NuevoDic(True): Set exts = NuevoDic(True)
    For Each key In gDeps.Keys
        partes = Split(key, vbTab)
        desde = partes(0): hasta = partes(1)
        If Left$(hasta, 10) = "[externo] " Then
            If Len(exts(desde)) > 0 Then exts(desde) = exts(desde) & ", "
            exts(desde) = exts(desde) & Mid$(hasta, 11)
        Else
            If Len(leeDe(desde)) > 0 Then leeDe(desde) = leeDe(desde) & ", "
            leeDe(desde) = leeDe(desde) & gAlias(hasta)
            If Len(leidaPor(hasta)) > 0 Then leidaPor(hasta) = leidaPor(hasta) & ", "
            leidaPor(hasta) = leidaPor(hasta) & gAlias(desde)
        End If
    Next key
    For i = 1 To wb.Sheets.Count
        h = wb.Sheets(i).Name
        filas(i, 20) = leeDe(h)
        filas(i, 21) = leidaPor(h)
        filas(i, 22) = exts(h)
        filas(i, 23) = ContarHall(h, "Alta")
        filas(i, 24) = ContarHall(h, "Media")
    Next i
End Sub

Private Function ContarHall(ByVal hoja As String, ByVal sev As String) As Long
    Dim x As Variant
    For Each x In gHall
        If x(0) = sev And StrComp(x(1), hoja, vbTextCompare) = 0 Then ContarHall = ContarHall + 1
    Next x
End Function

Private Sub GuardarTopPatrones(ByVal etq As String, ByVal nPat As Long, patN() As Long, patTxt() As String, patCelda() As String)
    Dim usado() As Boolean, j As Long, k As Long, mejor As Long, mejorN As Long, tope As Long
    If nPat = 0 Then Exit Sub
    ReDim usado(1 To nPat)
    tope = TOP_PATRONES
    If nPat < tope Then tope = nPat
    For j = 1 To tope
        mejor = 0: mejorN = -1
        For k = 1 To nPat
            If Not usado(k) And patN(k) > mejorN Then
                mejor = k: mejorN = patN(k)
            End If
        Next k
        usado(mejor) = True
        gPatrones.Add Array(etq, patN(mejor), "'" & Mostrar(patTxt(mejor)), patCelda(mejor))
    Next j
End Sub

'------------------------------------------------------------------------------
' Salida
'------------------------------------------------------------------------------
Private Function EscribirSalida(wb As Workbook, filas() As Variant, ByVal usarAlias As Boolean, ByVal segundos As Double) As Workbook
    Dim o As Workbook, ws As Worksheet, arr() As Variant, i As Long, j As Long, x As Variant
    Dim cab As Variant, sevs As Variant, s As Long, partes As Variant
    Dim n As Long, nForm As Double, nVis As Long, nOcu As Long, nMuy As Long, aisladas As String

    Set o = Workbooks.Add(xlWBATWorksheet)
    o.Worksheets(1).Name = "LEEME"

    ' --- Hojas
    Set ws = o.Worksheets.Add(After:=o.Worksheets(o.Worksheets.Count))
    ws.Name = "Hojas"
    cab = Array("n", "hoja", "visibilidad", "rango_declarado", "ultima_fila_real", "ultima_col_real", "formulas", _
        "patrones_distintos", "constantes_num", "constantes_texto", "errores", "filas_ocultas", "cols_ocultas", _
        "celdas_con_validacion", "formatos_condicionales", "protegida", "tablas", "tablas_dinamicas", "graficos", _
        "lee_de", "es_leida_por", "libros_externos", "hallazgos_alta", "hallazgos_media", _
        "proposito", "tipo (input/calculo/control/output/reporte/soporte/historico/obsoleta?)", "usuarios", _
        "frecuencia_uso", "fuente_datos", "actualizacion (manual/query/vinculo/pegado)", "periodo_y_unidades", _
        "problemas_conocidos", "prioridad (alta/media/baja)", "dudas")
    n = UBound(filas, 1)
    ReDim arr(1 To n + 1, 1 To NCOLS)
    For j = 1 To NCOLS
        arr(1, j) = cab(j - 1)
    Next j
    For i = 1 To n
        For j = 1 To NCOLS
            arr(i + 1, j) = filas(i, j)
        Next j
        arr(i + 1, 2) = "'" & filas(i, 2)
        For j = 17 To 22
            If VarType(filas(i, j)) = vbString Then
                If Len(filas(i, j)) > 0 Then arr(i + 1, j) = "'" & filas(i, j)
            End If
        Next j
        If IsNumeric(filas(i, 7)) Then nForm = nForm + filas(i, 7)
        Select Case filas(i, 3)
            Case "Visible": nVis = nVis + 1
            Case "Oculta": nOcu = nOcu + 1
            Case "Muy oculta": nMuy = nMuy + 1
        End Select
        If Len(filas(i, 20)) = 0 And Len(filas(i, 21)) = 0 Then
            If Len(aisladas) > 0 Then aisladas = aisladas & ", "
            aisladas = aisladas & filas(i, 2)
        End If
    Next i
    ws.Range("A1").Resize(n + 1, NCOLS).Value = arr
    FormatoTabla ws, NCOLS
    ws.Range(ws.Cells(1, 25), ws.Cells(n + 1, NCOLS)).Interior.Color = RGB(255, 242, 204)

    ' --- Dependencias
    Set ws = o.Worksheets.Add(After:=o.Worksheets(o.Worksheets.Count))
    ws.Name = "Dependencias"
    ReDim arr(1 To gDeps.Count + 1, 1 To 3)
    arr(1, 1) = "hoja": arr(1, 2) = "lee_de": arr(1, 3) = "celdas"
    i = 1
    For Each x In gDeps.Keys
        i = i + 1
        partes = Split(x, vbTab)
        arr(i, 1) = "'" & gAlias(partes(0))
        If Left$(partes(1), 10) = "[externo] " Then arr(i, 2) = "'" & partes(1) Else arr(i, 2) = "'" & gAlias(partes(1))
        arr(i, 3) = gDeps(x)
    Next x
    ws.Range("A1").Resize(i, 3).Value = arr
    FormatoTabla ws, 3

    ' --- Hallazgos (ordenados por severidad)
    Set ws = o.Worksheets.Add(After:=o.Worksheets(o.Worksheets.Count))
    ws.Name = "Hallazgos"
    AnadirDesbordes
    ReDim arr(1 To gHall.Count + 1, 1 To 9)
    cab = Array("id", "severidad", "hoja", "celda_rango", "tipo", "detalle", "certeza", "revisado_por", "conclusion")
    For j = 1 To 9
        arr(1, j) = cab(j - 1)
    Next j
    sevs = Array("Alta", "Media", "Baja", "Info")
    i = 1
    For s = 0 To 3
        For Each x In gHall
            If x(0) = sevs(s) Then
                i = i + 1
                arr(i, 1) = "F" & Format(i - 1, "0000"): arr(i, 2) = x(0): arr(i, 3) = "'" & gAlias(x(1))
                arr(i, 4) = x(2): arr(i, 5) = x(3): arr(i, 6) = Seguro(x(4))
                Select Case x(3)
                    Case "Referencia rota #REF!", "Vinculo a libro externo", "Error en celda", "Rango usado inflado"
                        arr(i, 7) = "Alta"
                    Case Else
                        arr(i, 7) = "Media"
                End Select
            End If
        Next x
    Next s
    ws.Range("A1").Resize(i, 9).Value = arr
    FormatoTabla ws, 9
    ws.Range(ws.Cells(1, 8), ws.Cells(i, 9)).Interior.Color = RGB(255, 242, 204)

    ' --- Patrones
    Set ws = o.Worksheets.Add(After:=o.Worksheets(o.Worksheets.Count))
    ws.Name = "Patrones"
    EscribirColeccion ws, gPatrones, Array("hoja", "celdas", "patron_r1c1", "ejemplo_celda")

    ' --- Objetos: nombres, tablas, tablas dinamicas, vinculos, conexiones
    Set ws = o.Worksheets.Add(After:=o.Worksheets(o.Worksheets.Count))
    ws.Name = "Objetos"
    EscribirObjetos ws, wb

    ' --- Power Query
    Set ws = o.Worksheets.Add(After:=o.Worksheets(o.Worksheets.Count))
    ws.Name = "PowerQuery"
    EscribirPowerQuery ws, wb

    ' --- LEEME
    Set ws = o.Worksheets("LEEME")
    ws.Range("A1").Value = "Inventario estructural del libro"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Range("A3").Value = "Libro"
    ws.Range("B3").Value = "'" & IIf(usarAlias, "(nombre oculto)", wb.Name)
    ws.Range("A4").Value = "Fecha del inventario"
    ws.Range("B4").Value = "'" & Format(Now, "yyyy-mm-dd hh:nn")
    ws.Range("A5").Value = "Duracion (segundos)"
    ws.Range("B5").Value = Round(segundos, 0)
    ws.Range("A6").Value = "Hojas"
    ws.Range("B6").Value = "'" & n & " (" & nVis & " visibles, " & nOcu & " ocultas, " & nMuy & " muy ocultas)"
    ws.Range("A7").Value = "Formulas"
    ws.Range("B7").Value = nForm
    ws.Range("A8").Value = "Hallazgos"
    ws.Range("B8").Value = "'" & ResumenSeveridad()
    ws.Range("A9").Value = "Tablas / tablas dinamicas / nombres"
    ws.Range("B9").Value = "'" & gTablas.Count & " / " & gPivots.Count & " / " & gNombres.Count
    ws.Range("A10").Value = "Macros VBA en el libro"
    ws.Range("B10").Value = TieneMacros(wb)
    ws.Range("A11").Value = "Hojas sin dependencias (revisar, no borrar)"
    ws.Range("B11").Value = "'" & IIf(Len(aisladas) > 0, aisladas, "ninguna")
    ws.Range("A13").Value = "Contiene"
    ws.Range("B13").Value = "Estructura: hojas, visibilidad, recuentos, formulas normalizadas (R1C1), dependencias, nombres, tablas, conexiones y codigo de Power Query."
    ws.Range("A14").Value = "No contiene"
    ws.Range("B14").Value = "Valores de celdas. Los textos entre comillas de las formulas y de Power Query aparecen como <txt> y las rutas o URL solo con el nombre del archivo."
    ws.Range("A15").Value = "Si contiene"
    ws.Range("B15").Value = "Nombres de hojas" & IIf(usarAlias, " (con alias H01...)", "") & ", de tablas, de columnas de tablas, de nombres definidos, de conexiones y de consultas, los nombres de los pasos de Power Query y los numeros escritos dentro de formulas. Revisalos antes de compartir: no deben llevar nombres de personas ni de empresas."
    ws.Range("A17").Value = "Siguiente paso"
    ws.Range("B17").Value = "1) Completa las columnas amarillas de la hoja Hojas. 2) Guarda este libro como Inventario_estructura.xlsx. 3) Compartelo."
    ws.Range("A3:A17").Font.Bold = True
    ws.Columns("A").ColumnWidth = 40
    ws.Columns("B").ColumnWidth = 110
    ws.Range("B3:B17").WrapText = True
    Set EscribirSalida = o
End Function

Private Sub EscribirObjetos(ws As Worksheet, wb As Workbook)
    Dim fila As Long, v As Variant, i As Long, cn As Object, tipo As String, alAbrir As String
    fila = 1
    fila = BloqueColeccion(ws, fila, "NOMBRES DEFINIDOS", gNombres, Array("nombre", "ambito", "oculto", "refiere_a", "roto"))
    fila = BloqueColeccion(ws, fila, "TABLAS", gTablas, Array("hoja", "tabla", "rango", "n_columnas", "columnas"))
    fila = BloqueColeccion(ws, fila, "TABLAS DINAMICAS", gPivots, Array("hoja", "tabla_dinamica", "ubicacion", "origen"))

    ws.Cells(fila, 1).Value = "VINCULOS A OTROS LIBROS (solo nombre de archivo)"
    ws.Cells(fila, 1).Font.Bold = True
    fila = fila + 1
    On Error Resume Next
    v = Empty
    v = wb.LinkSources(xlExcelLinks)
    If IsArray(v) Then
        For i = LBound(v) To UBound(v)
            ws.Cells(fila, 1).Value = "'" & NombreArchivo(CStr(v(i)))
            fila = fila + 1
        Next i
    Else
        ws.Cells(fila, 1).Value = "ninguno"
        fila = fila + 1
    End If
    fila = fila + 1

    ws.Cells(fila, 1).Value = "CONEXIONES"
    ws.Cells(fila, 1).Font.Bold = True
    fila = fila + 1
    ws.Cells(fila, 1).Value = "nombre": ws.Cells(fila, 2).Value = "tipo": ws.Cells(fila, 3).Value = "refresca_al_abrir"
    ws.Range(ws.Cells(fila, 1), ws.Cells(fila, 3)).Font.Bold = True
    fila = fila + 1
    For Each cn In wb.Connections
        tipo = "": alAbrir = ""
        Select Case cn.Type
            Case 1: tipo = "OLE DB"
            Case 2: tipo = "ODBC"
            Case 3: tipo = "XML"
            Case 4: tipo = "Texto"
            Case 5: tipo = "Web"
            Case 6: tipo = "Fuente de datos"
            Case 7: tipo = "Modelo de datos"
            Case 8: tipo = "Hoja de calculo"
            Case Else: tipo = "Otro"
        End Select
        If cn.Type = 1 Then
            If EsPowerQuery(cn) Then tipo = "Power Query"
            alAbrir = RefrescaAlAbrir(cn)
        End If
        ws.Cells(fila, 1).Value = "'" & cn.Name
        ws.Cells(fila, 2).Value = tipo
        ws.Cells(fila, 3).Value = alAbrir
        fila = fila + 1
    Next cn
    ws.Columns("A:E").ColumnWidth = 30
End Sub

Private Function EsPowerQuery(cn As Object) As Boolean
    Dim t As String
    On Error GoTo Fin
    t = cn.OLEDBConnection.Connection
    EsPowerQuery = (InStr(1, t, "Mashup", vbTextCompare) > 0)
Fin:
End Function

Private Function RefrescaAlAbrir(cn As Object) As String
    Dim b As Boolean
    On Error GoTo Fin
    b = cn.OLEDBConnection.RefreshOnFileOpen
    If b Then RefrescaAlAbrir = "si"
Fin:
End Function

Private Sub EscribirPowerQuery(ws As Worksheet, wb As Workbook)
    Dim i As Long, q As Object, fila As Long, wbo As Object
    ws.Range("A1").Value = "consulta"
    ws.Range("B1").Value = "codigo M (textos entre comillas como <txt>; rutas y URL solo con el nombre del archivo)"
    ws.Range("A1:B1").Font.Bold = True
    fila = 2
    Set wbo = wb   ' enlace tardio: Queries no existe en Excel 2013
    On Error Resume Next
    For i = 1 To wbo.Queries.Count
        Set q = wbo.Queries(i)
        ws.Cells(fila, 1).Value = "'" & q.Name
        ws.Cells(fila, 2).Value = "'" & Left$(EnmascararM(q.Formula), 32000)
        fila = fila + 1
    Next i
    If fila = 2 Then ws.Range("A2").Value = "Sin consultas de Power Query (o version de Excel sin acceso a ellas)"
    ws.Columns("A").ColumnWidth = 30
    ws.Columns("B").ColumnWidth = 120
    ws.Columns("B").WrapText = True
End Sub

Private Sub EscribirEquivalencias()
    Dim e As Workbook, ws As Worksheet, i As Long, key As Variant
    Set e = Workbooks.Add(xlWBATWorksheet)
    Set ws = e.Worksheets(1)
    ws.Name = "NO_COMPARTIR"
    ws.Range("A1").Value = "EQUIVALENCIAS DE ALIAS - NO COMPARTIR"
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = "alias"
    ws.Range("B2").Value = "hoja_real"
    i = 2
    For Each key In gAlias.Keys
        i = i + 1
        ws.Cells(i, 1).Value = gAlias(key)
        ws.Cells(i, 2).Value = "'" & CStr(key)
    Next key
    ws.Columns("A:B").AutoFit
End Sub

Private Function BloqueColeccion(ws As Worksheet, ByVal fila As Long, ByVal titulo As String, col As Collection, cab As Variant) As Long
    Dim j As Long, x As Variant
    ws.Cells(fila, 1).Value = titulo
    ws.Cells(fila, 1).Font.Bold = True
    fila = fila + 1
    For j = 0 To UBound(cab)
        ws.Cells(fila, j + 1).Value = cab(j)
    Next j
    ws.Range(ws.Cells(fila, 1), ws.Cells(fila, UBound(cab) + 1)).Font.Bold = True
    fila = fila + 1
    For Each x In col
        For j = 0 To UBound(cab)
            ws.Cells(fila, j + 1).Value = Celda(x(j))
        Next j
        fila = fila + 1
    Next x
    If col.Count = 0 Then
        ws.Cells(fila, 1).Value = "ninguno"
        fila = fila + 1
    End If
    BloqueColeccion = fila + 1
End Function

Private Sub EscribirColeccion(ws As Worksheet, col As Collection, cab As Variant)
    Dim arr() As Variant, i As Long, j As Long, x As Variant, nc As Long
    nc = UBound(cab) + 1
    ReDim arr(1 To col.Count + 1, 1 To nc)
    For j = 1 To nc
        arr(1, j) = cab(j - 1)
    Next j
    i = 1
    For Each x In col
        i = i + 1
        For j = 1 To nc
            arr(i, j) = Celda(x(j - 1))
        Next j
    Next x
    ws.Range("A1").Resize(i, nc).Value = arr
    FormatoTabla ws, nc
End Sub

Private Sub FormatoTabla(ws As Worksheet, ByVal nc As Long)
    On Error Resume Next
    ws.Range(ws.Cells(1, 1), ws.Cells(1, nc)).Font.Bold = True
    ws.Range(ws.Cells(1, 1), ws.Cells(1, nc)).Interior.Color = RGB(217, 225, 242)
    ws.Range("A1").CurrentRegion.AutoFilter
    ws.Columns.ColumnWidth = 18
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
End Sub

Private Function ResumenSeveridad() As String
    Dim x As Variant, a As Long, m As Long, b As Long, inf As Long
    For Each x In gHall
        Select Case x(0)
            Case "Alta": a = a + 1
            Case "Media": m = m + 1
            Case "Baja": b = b + 1
            Case Else: inf = inf + 1
        End Select
    Next x
    ResumenSeveridad = a & " alta, " & m & " media, " & b & " baja, " & inf & " info"
End Function

Private Function TieneMacros(wb As Workbook) As String
    On Error Resume Next
    TieneMacros = "desconocido"
    TieneMacros = IIf(wb.HasVBProject, "si", "no")
End Function

'------------------------------------------------------------------------------
' Hallazgos
'------------------------------------------------------------------------------
Private Sub Emitir(ByVal sev As String, ByVal hoja As String, ByVal rango As String, ByVal tipo As String, ByVal detalle As String)
    Dim key As String
    key = hoja & vbTab & tipo
    gCap(key) = gCap(key) + 1
    If gCap(key) <= MAX_POR_TIPO Then gHall.Add Array(sev, hoja, rango, tipo, detalle)
End Sub

Private Sub AnadirDesbordes()
    Dim key As Variant, partes As Variant
    For Each key In gCap.Keys
        If gCap(key) > MAX_POR_TIPO Then
            partes = Split(key, vbTab)
            gHall.Add Array("Info", partes(0), "", partes(1), "... y " & (gCap(key) - MAX_POR_TIPO) & " casos mas no listados")
        End If
    Next key
End Sub

Private Sub EmitirError(ByVal hoja As String, ByVal celda As String, ByVal v As Variant, ByVal origen As String)
    Dim t As String
    t = TextoError(v)
    Emitir IIf(t = "#REF!", "Alta", "Media"), hoja, celda, "Error en celda", t & " (" & origen & ")"
End Sub

Private Sub SumarDep(ByVal desde As String, ByVal hasta As String, ByVal n As Long)
    Dim key As String
    key = desde & vbTab & hasta
    gDeps(key) = gDeps(key) + n
End Sub

'------------------------------------------------------------------------------
' Utilidades
'------------------------------------------------------------------------------
Private Function NuevoDic(ByVal sinMayusculas As Boolean) As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    If sinMayusculas Then d.CompareMode = vbTextCompare Else d.CompareMode = vbBinaryCompare
    Set NuevoDic = d
End Function

Private Function NuevaRe(ByVal patron As String, Optional ByVal ignorarMayus As Boolean = False) As Object
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = patron
    re.Global = True
    re.IgnoreCase = ignorarMayus
    Set NuevaRe = re
End Function

Private Sub IniciarRegex()
    Dim L As String, LD As String
    ' letras latinas con tilde: U+00C0 a U+017F (escritas con ChrW para que el archivo sea ASCII)
    L = "A-Za-z_" & ChrW(192) & "-" & ChrW(383)
    LD = "A-Za-z0-9_." & ChrW(192) & "-" & ChrW(383)
    Set reTxt = NuevaRe("""(?:[^""]|"""")*""")
    Set reURL = NuevaRe("https?://[^\s""')]+", True)
    Set reSheetQ = NuevaRe("'((?:[^']|'')+)'!")
    Set reSheetU = NuevaRe("(^|[=(,+\-*/&^<>:;{\s])([" & L & "][" & LD & "]*)!")
    Set reExtU = NuevaRe("\[([^\]\[]+\.xl[a-zA-Z]+)\][^!'\s\[\]()+\-*/,;:=&^<>]*!")
    Set reTabla = NuevaRe("([" & L & "\\][" & LD & "]*)\[")
    Set reToken = NuevaRe("[" & L & "\\][" & LD & "]*")
    Set reRef = NuevaRe("R(\[-?[0-9]+\]|[0-9]+)?C(\[-?[0-9]+\]|[0-9]+)?")
    Set reRango = NuevaRe("[RC](\[-?[0-9]+\]|[0-9]+)?:[RC](\[-?[0-9]+\]|[0-9]+)?")
    Set reBr = NuevaRe("\[[^\]]*\]")
    Set reNum = NuevaRe("(^|[^A-Za-z_0-9.])([0-9]+(\.[0-9]+)?)")
    Set reVol = NuevaRe("(^|[^A-Za-z0-9_])(INDIRECT|OFFSET|NOW|TODAY|RAND|RANDBETWEEN|CELL|INFO)\(", True)
    Set reIfErr = NuevaRe("(^|[^A-Za-z0-9_])(IFERROR|IFNA)\(", True)
    Set reColEntera = NuevaRe("(^|[^\]0-9R])C(\[-?[0-9]+\]|[0-9]+)?:C(\[-?[0-9]+\]|[0-9]+)?(?![0-9\[])")
    Set reRutaWin = NuevaRe("(?:[A-Za-z]:\\|\\\\)")
    Set reRutaQ = NuevaRe("'((?:[^'\[!]|'')*)\[([^\]]+)\]((?:[^']|'')*)'!")
    Set reFilaEntera = NuevaRe("(^|[^\]0-9C])R(\[-?[0-9]+\]|[0-9]+)?:R(\[-?[0-9]+\]|[0-9]+)?(?![0-9\[C])")
End Sub

Private Function Enmascarar(ByVal s As String) As String
    Enmascarar = EnmascararURL(QuitarRutas(reTxt.Replace(s, "<txt>")))
End Function

Private Function EnmascararURL(ByVal s As String) As String
    Dim m As Object, res As String
    res = s
    For Each m In reURL.Execute(s)
        res = Replace(res, m.Value, "<url .../" & NombreArchivo(m.Value) & ">")
    Next m
    EnmascararURL = res
End Function

Private Function NombreArchivo(ByVal ruta As String) As String
    Dim t As String, pos As Long
    t = Replace(Replace(ruta, "%20", " "), "\", "/")
    Do While Len(t) > 0
        If Right$(t, 1) <> "/" Then Exit Do
        t = Left$(t, Len(t) - 1)
    Loop
    pos = InStrRev(t, "/")
    If pos > 0 Then t = Mid$(t, pos + 1)
    NombreArchivo = t
End Function

' Sustituye los nombres de hoja de una formula por su alias (H01...).
' Trata referencias sin comillas (Hoja!), con comillas ('Mi hoja'!) y 3D ('Hoja A:Hoja B'!).
Private Function AliasEnTexto(ByVal s As String) As String
    Dim m As Object, res As String, pos As Long, nm As String, partes As Variant, j As Long, ok As Boolean
    If Not gUsarAlias Then AliasEnTexto = s: Exit Function
    ' 1) sin comillas
    res = "": pos = 1
    For Each m In reSheetU.Execute(s)
        nm = m.SubMatches(1)
        If gAlias.Exists(nm) Then
            res = res & Mid$(s, pos, m.FirstIndex + 1 - pos) & m.SubMatches(0) & gAlias(nm) & "!"
            pos = m.FirstIndex + m.Length + 1
        End If
    Next m
    s = res & Mid$(s, pos)
    ' 2) con comillas (los libros externos no se tocan)
    res = "": pos = 1
    For Each m In reSheetQ.Execute(s)
        nm = Replace(m.SubMatches(0), "''", "'")
        If InStr(nm, "[") = 0 Then
            partes = Split(nm, ":")
            ok = True
            For j = LBound(partes) To UBound(partes)
                If gAlias.Exists(partes(j)) Then partes(j) = gAlias(partes(j)) Else ok = False
            Next j
            If ok Then
                res = res & Mid$(s, pos, m.FirstIndex + 1 - pos) & Join(partes, ":") & "!"
                pos = m.FirstIndex + m.Length + 1
            End If
        End If
    Next m
    AliasEnTexto = res & Mid$(s, pos)
End Function

' 'C:\ruta\[Libro.xlsx]Hoja'!  ->  '[Libro.xlsx]Hoja'!   (quita carpetas y URL)
Private Function QuitarRutas(ByVal s As String) As String
    If InStr(s, "[") = 0 Then QuitarRutas = s: Exit Function
    QuitarRutas = reRutaQ.Replace(s, "'[$2]$3'!")
End Function

' Texto de una formula listo para mostrar: sin rutas, con alias y recortado
Private Function Mostrar(ByVal s As String) As String
    Mostrar = Corta(AliasEnTexto(QuitarRutas(s)))
End Function

' Codigo M de Power Query: textos -> <txt>; rutas y URL -> solo el nombre del archivo.
' Se conservan los nombres de paso #"..." para poder seguir la consulta.
Private Function EnmascararM(ByVal s As String) As String
    Dim m As Object, res As String, pos As Long, dentro As String, previo As String
    pos = 1
    For Each m In reTxt.Execute(s)
        res = res & Mid$(s, pos, m.FirstIndex + 1 - pos)
        previo = ""
        If m.FirstIndex > 0 Then previo = Mid$(s, m.FirstIndex, 1)
        dentro = Mid$(m.Value, 2, Len(m.Value) - 2)
        If previo = "#" Then
            res = res & m.Value
        ElseIf reURL.Test(dentro) Or reRutaWin.Test(dentro) Then
            res = res & """<archivo " & NombreArchivo(dentro) & ">"""
        Else
            res = res & """<txt>"""
        End If
        pos = m.FirstIndex + m.Length + 1
    Next m
    EnmascararM = EnmascararURL(res & Mid$(s, pos))
End Function

' Evita que un texto que empieza por = + - @ se interprete como formula
Private Function Celda(ByVal x As Variant) As Variant
    Celda = x
    If VarType(x) = vbString Then
        If Len(x) > 0 Then
            If InStr("=+-@", Left$(x, 1)) > 0 Then Celda = "'" & x
        End If
    End If
End Function

Private Function RegexDisponible() As Boolean
    Dim re As Object
    On Error GoTo Fin
    Set re = CreateObject("VBScript.RegExp")
    RegexDisponible = Not re Is Nothing
Fin:
End Function

Private Function Corta(ByVal s As String) As String
    If Len(s) > 300 Then Corta = Left$(s, 300) & "..." Else Corta = s
End Function

Private Function Seguro(ByVal s As String) As String
    If Len(s) > 0 Then
        If InStr("=+-@", Left$(s, 1)) > 0 Then s = "'" & s
    End If
    Seguro = Left$(s, 32000)
End Function

Private Function Unir(d As Object) As String
    Dim key As Variant, res As String
    For Each key In d.Keys
        If Len(res) > 0 Then res = res & ", "
        res = res & CStr(key)
    Next key
    Unir = res
End Function

Private Function ColLetra(ByVal n As Long) As String
    Dim s As String, r As Long
    Do While n > 0
        r = (n - 1) Mod 26
        s = Chr$(65 + r) & s
        n = (n - 1) \ 26
    Loop
    ColLetra = s
End Function

Private Function TextoVisible(ByVal v As Long) As String
    Select Case v
        Case -1: TextoVisible = "Visible"
        Case 0: TextoVisible = "Oculta"
        Case 2: TextoVisible = "Muy oculta"
        Case Else: TextoVisible = CStr(v)
    End Select
End Function

Private Function TextoError(ByVal v As Variant) As String
    ' CStr de un error de Excel devuelve "Error 2023", "Error 2042", ...
    Select Case Val(Mid$(CStr(v), 7))
        Case 2023: TextoError = "#REF!"
        Case 2042: TextoError = "#N/A"
        Case 2007: TextoError = "#DIV/0!"
        Case 2015: TextoError = "#VALUE!"
        Case 2029: TextoError = "#NAME?"
        Case 2036: TextoError = "#NUM!"
        Case 2000: TextoError = "#NULL!"
        Case 2045: TextoError = "#SPILL!"
        Case 2050: TextoError = "#CALC!"
        Case Else: TextoError = "error"
    End Select
End Function
