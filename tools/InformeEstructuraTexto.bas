Attribute VB_Name = "InformeEstructuraTexto"
'==============================================================================
' INFORME ESTRUCTURAL EN TEXTO PLANO, POR BLOQUES PARA PEGAR EN UN CHAT
'
' Uso: ejecutar la macro  InformeEstructura  y elegir la COPIA del libro.
'
' Abre la copia en solo lectura (sin actualizar vinculos, sin recalcular y sin
' ejecutar sus macros) y escribe varios archivos .txt en una carpeta LOCAL del
' equipo (%LOCALAPPDATA%\InformeEstructuraExcel\...), que no se sincroniza
' con OneDrive ni SharePoint:
'   Bloque_01_de_NN.txt, Bloque_02_de_NN.txt ...  -> se copian y pegan en el chat
'   NO_PEGAR_correspondencia_alias.txt            -> solo para el usuario
'
' El informe NO contiene valores de celdas, resultados, filas de datos, nombres
' reales de hojas, tablas o nombres definidos, rutas ni vinculos externos.
' En las formulas: textos -> <txt>, numeros no genericos -> <n>,
' otros libros -> <externo>, columnas de tabla no genericas -> <col>.
' Los encabezados solo se muestran si todas sus palabras son de un vocabulario
' generico (renta, fecha, inicio, m2...); si no, aparecen como <generico>.
'
' Requisitos: Excel para Windows (2016, 2019, 2021 o Microsoft 365).
'==============================================================================
Option Explicit

Private Const MAX_CELDAS As Double = 6000000  ' celdas analizadas por hoja como maximo
Private Const BLOQUE_CELDAS As Long = 200000  ' celdas leidas de una vez (memoria)
Private Const MAX_CHARS_BLOQUE As Long = 7000 ' tamano maximo de cada bloque de texto
Private Const TOP_PATRONES As Long = 12       ' patrones listados por hoja
Private Const MAX_UBIC As Long = 8            ' ubicaciones listadas por senal
Private Const MAX_COLS_ENC As Long = 60       ' columnas de encabezado listadas
Private Const FILAS_ENC As Long = 30          ' filas donde se busca el encabezado
Private Const LARGO_PATRON As Long = 220      ' caracteres por patron
Private Const MAX_NOMBRES As Long = 80        ' nombres definidos listados

' Marcadores internos (caracteres Unicode de uso privado; no salen al informe)
Private Const PH_HOJA As Long = 57344
Private Const PH_TABLA As Long = 58368
Private Const PH_NOMBRE As Long = 59392
Private Const PH_HOLD As Long = 60416
Private Const PH_TAM As Long = 1023

' Senales por hoja
Private Const S_REF As Long = 1
Private Const S_EXT As Long = 2
Private Const S_ERR As Long = 3
Private Const S_VOL As Long = 4
Private Const S_IFERR As Long = 5
Private Const S_NUM As Long = 6
Private Const S_COLFULL As Long = 7
Private Const S_DISTCOL As Long = 8
Private Const S_DISTFILA As Long = 9
Private Const S_PEGADO As Long = 10
Private Const S_INFLADO As Long = 11
Private Const S_PARCIAL As Long = 12
Private Const N_SEN As Long = 12

Private gHojaIdx As Object      ' hoja real -> indice
Private gTablaIdx As Object     ' tabla real -> indice
Private gTablaHoja As Object    ' tabla real -> indice de su hoja
Private gNombreIdx As Object    ' nombre definido -> indice
Private gNombreHojas As Object  ' nombre definido -> indices de hoja (separados por espacio)
Private gVocab As Object        ' palabras genericas para encabezados
Private gDeps As Object         ' "desde|hasta" -> celdas
Private gExt() As Double        ' celdas con vinculo externo por hoja
Private gInv() As String        ' linea de inventario por hoja
Private gDet() As String        ' detalle por hoja
Private gVis() As Long
Private gNForm As Double, gNPat As Double, gNPatGen As Double, gNGenerico As Long
Private gTablasTxt As String, gPivotsTxt As String, gNombresTxt As String
Private gNTablas As Long, gNPivots As Long, gNNombres As Long

Private senN(1 To N_SEN) As Double
Private senLoc(1 To N_SEN) As String
Private senNLoc(1 To N_SEN) As Long

Private reTxt As Object, reSheetQ As Object, reSheetU As Object, reExtU As Object
Private reBr As Object, reEntero As Object, reToken As Object, reNumTok As Object
Private reVol As Object, reIfErr As Object, reColEntera As Object, reFilaEntera As Object, reRCtok As Object

'------------------------------------------------------------------------------
Public Sub InformeEstructura()
    Dim ruta As Variant, wb As Workbook, abierto As Workbook, nombreArchivo As String
    Dim calcPrev As Long, linksPrev As Boolean, segPrev As Long, t0 As Single
    Dim sh As Object, lo As Object, i As Long, n As Long
    Dim carpeta As String, nBloques As Long, msg As String

    ruta = Application.GetOpenFilename( _
        "Libros de Excel (*.xlsx;*.xlsm;*.xlsb;*.xls),*.xlsx;*.xlsm;*.xlsb;*.xls", , _
        "Elige la COPIA del libro que quieres describir")
    If VarType(ruta) = vbBoolean Then Exit Sub

    nombreArchivo = Mid$(CStr(ruta), InStrRev(CStr(ruta), Application.PathSeparator) + 1)
    For Each abierto In Workbooks
        If StrComp(abierto.Name, nombreArchivo, vbTextCompare) = 0 Then
            MsgBox "Ya hay un libro abierto con ese mismo nombre." & vbCrLf & _
                "Cierralo y vuelve a ejecutar la macro.", vbExclamation, "Informe estructural"
            Exit Sub
        End If
    Next abierto
    If Not RegexDisponible() Then
        MsgBox "Este Excel no permite usar expresiones regulares (VBScript.RegExp)." & vbCrLf & _
            "Haz una captura de este mensaje y compartela.", vbExclamation, "Informe estructural"
        Exit Sub
    End If

    t0 = Timer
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
    Application.AutomationSecurity = 3             ' msoAutomationSecurityForceDisable

    IniciarRegex
    CargarVocabulario
    Set gHojaIdx = NuevoDic(True): Set gTablaIdx = NuevoDic(True): Set gTablaHoja = NuevoDic(True)
    Set gNombreIdx = NuevoDic(True): Set gNombreHojas = NuevoDic(True): Set gDeps = NuevoDic(False)
    gNForm = 0: gNPat = 0: gNPatGen = 0: gNGenerico = 0
    gTablasTxt = "": gPivotsTxt = "": gNombresTxt = "": gNTablas = 0: gNPivots = 0: gNNombres = 0

    Application.StatusBar = "Abriendo la copia en solo lectura..."
    Set wb = Workbooks.Open(Filename:=CStr(ruta), UpdateLinks:=0, ReadOnly:=True, _
                            AddToMru:=False, Notify:=False)

    n = wb.Sheets.Count
    ReDim gExt(1 To n): ReDim gInv(1 To n): ReDim gDet(1 To n): ReDim gVis(1 To n)
    For i = 1 To n
        gHojaIdx(wb.Sheets(i).Name) = i
    Next i
    For i = 1 To n
        Set sh = wb.Sheets(i)
        If TypeName(sh) = "Worksheet" Then
            For Each lo In sh.ListObjects
                If Not gTablaIdx.Exists(lo.Name) Then
                    gTablaIdx(lo.Name) = gTablaIdx.Count + 1
                    gTablaHoja(lo.Name) = i
                End If
            Next lo
        End If
    Next i
    CargarNombres wb

    For i = 1 To n
        Set sh = wb.Sheets(i)
        Application.StatusBar = "Analizando " & AliasHoja(i) & " de " & n & "..."
        DoEvents
        gVis(i) = sh.Visible
        If TypeName(sh) = "Worksheet" Then
            AnalizarHoja sh, i
        Else
            gInv(i) = AliasHoja(i) & " | " & TextoVisible(sh.Visible) & " | hoja de grafico (sin celdas)"
            gDet(i) = "--- " & AliasHoja(i) & " (" & TextoVisible(sh.Visible) & ") ---" & vbCrLf & "Hoja de grafico: sin celdas ni formulas."
        End If
    Next i

    Application.StatusBar = "Escribiendo el informe..."
    carpeta = CarpetaSalida()
    nBloques = EscribirBloques(carpeta, ConstruirUnidades(wb, n))
    EscribirCorrespondencias carpeta, wb

    wb.Close SaveChanges:=False
    Set wb = Nothing
    Restaurar calcPrev, linksPrev, segPrev

    On Error Resume Next
    Shell "explorer.exe """ & carpeta & """", vbNormalFocus
    Shell "notepad.exe """ & carpeta & "\" & NombreBloque(1, nBloques) & """", vbNormalFocus
    On Error GoTo 0
    MsgBox "Informe creado en " & Format(Timer - t0, "0") & " segundos: " & nBloques & " bloques." & vbCrLf & vbCrLf & _
        "Carpeta (solo en este equipo):" & vbCrLf & carpeta & vbCrLf & vbCrLf & _
        "1. " & NombreBloque(1, nBloques) & " ya esta abierto en el Bloc de notas." & vbCrLf & _
        "2. Ctrl+A, Ctrl+C y pegalo en el chat del proyecto." & vbCrLf & _
        "3. Repite con cada bloque, en orden." & vbCrLf & vbCrLf & _
        "NO pegues el archivo NO_PEGAR_correspondencia_alias.txt.", vbInformation, "Informe estructural"
    Exit Sub

Fallo:
    If Err.Number = 18 Then
        msg = "Cancelado con la tecla Esc."
    Else
        msg = "Error " & Err.Number & ": " & Err.Description
    End If
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Restaurar calcPrev, linksPrev, segPrev
    MsgBox "No se pudo completar el informe." & vbCrLf & msg & vbCrLf & vbCrLf & _
        "Haz una captura de este mensaje y compartela.", vbExclamation, "Informe estructural"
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
Private Sub AnalizarHoja(ws As Object, ByVal idx As Long)
    Dim f As Object, ur As Object, rg As Object
    Dim lastR As Long, lastC As Long, urLast As Long, filasBloque As Long
    Dim fa As Variant, va As Variant, pid() As Long, encN(1 To FILAS_ENC) As Long
    Dim r As Long, c As Long, r0 As Long, r1 As Long, rr As Long, k As Long, j As Long, mejor As Long
    Dim s As String, p As String, gen As String, key As Variant
    Dim pats As Object, patN() As Long, patCelda() As String, patTxt() As String, nPat As Long
    Dim nForm As Long, nNum As Long, nTxt As Long, nErr As Long, nRefExt As Long, nNumF As Long
    Dim hojasRef As Object, genDic As Object, genN() As Double, genCelda() As String, genTxt() As String, nGen As Long
    Dim det As String, inv As String, filaEnc As Long, ocultasF As Variant, ocultasC As Variant
    Dim nTab As Long, nPiv As Long

    For k = 1 To N_SEN
        senN(k) = 0: senLoc(k) = "": senNLoc(k) = 0
    Next k

    Set ur = ws.UsedRange
    nTab = ws.ListObjects.Count
    nPiv = PivotsDeHoja(ws, idx)
    TablasDeHoja ws, idx

    Set f = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, _
                          SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    If f Is Nothing Then
        gInv(idx) = AliasHoja(idx) & " | " & TextoVisible(ws.Visible) & " | vacia (rango usado " & _
            ur.Address(False, False) & ")"
        gDet(idx) = "--- " & AliasHoja(idx) & " (" & TextoVisible(ws.Visible) & ") ---" & vbCrLf & "Hoja vacia."
        Exit Sub
    End If
    lastR = f.Row
    Set f = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, _
                          SearchOrder:=xlByColumns, SearchDirection:=xlPrevious, MatchCase:=False)
    lastC = f.Column

    urLast = ur.Row + ur.Rows.Count - 1
    If urLast - lastR > 1000 And urLast > 2 * lastR Then
        AddSen S_INFLADO, "declarado hasta la fila " & urLast & ", contenido hasta la fila " & lastR, 1
    End If
    If CDbl(lastR) * CDbl(lastC) > MAX_CELDAS Then
        AddSen S_PARCIAL, "se analizan las primeras " & Int(MAX_CELDAS / lastC) & " filas de " & lastR, 1
        lastR = Int(MAX_CELDAS / lastC)
    End If
    ocultasF = ContarOcultas(ws, lastR, True)
    ocultasC = ContarOcultas(ws, lastC, False)

    ReDim pid(1 To lastR, 1 To lastC)
    Set pats = NuevoDic(False)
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
                            AddSen S_ERR, ColLetra(c) & r, 1
                        End If
                    Else
                        Select Case VarType(va(rr, c))
                            Case vbDouble, vbCurrency, vbDate, vbInteger, vbLong, vbSingle, vbDecimal
                                nNum = nNum + 1: pid(r, c) = -1
                            Case vbError
                                nErr = nErr + 1: pid(r, c) = -3
                                AddSen S_ERR, ColLetra(c) & r, 1
                            Case vbString
                                nTxt = nTxt + 1: pid(r, c) = -2
                                If r <= FILAS_ENC Then encN(r) = encN(r) + 1
                            Case Else
                                nTxt = nTxt + 1: pid(r, c) = -2
                        End Select
                    End If
                End If
            Next c
            If (r Mod 2000) = 0 Then
                Application.StatusBar = "Analizando " & AliasHoja(idx) & ": fila " & r & " de " & lastR
                DoEvents
            End If
        Next r
        fa = Empty: va = Empty
    Next r0

    ' patrones: senales, dependencias y generalizacion
    Set genDic = NuevoDic(False)
    ReDim genN(1 To nPat + 1): ReDim genCelda(1 To nPat + 1): ReDim genTxt(1 To nPat + 1)
    For k = 1 To nPat
        p = patTxt(k)
        Set hojasRef = NuevoDic(False)
        gen = Generalizar(p, hojasRef, nRefExt, nNumF)
        For Each key In hojasRef.Keys
            If CLng(key) <> idx Then SumarDep idx, CLng(key), patN(k)
        Next key
        If nRefExt > 0 Then
            gExt(idx) = gExt(idx) + patN(k)
            AddSen S_EXT, patCelda(k), patN(k)
        End If
        If InStr(1, p, "#REF!", vbTextCompare) > 0 Then AddSen S_REF, patCelda(k), patN(k)
        If reVol.Test(p) Then AddSen S_VOL, patCelda(k), patN(k)
        If reIfErr.Test(p) Then AddSen S_IFERR, patCelda(k), patN(k)
        If nNumF > 0 Then AddSen S_NUM, patCelda(k), patN(k)
        If reColEntera.Test(p) Or reFilaEntera.Test(p) Then AddSen S_COLFULL, patCelda(k), patN(k)
        If genDic.Exists(gen) Then
            j = genDic(gen)
        Else
            nGen = nGen + 1: j = nGen
            genDic.Add gen, j
            genTxt(j) = gen: genCelda(j) = patCelda(k)
        End If
        genN(j) = genN(j) + patN(k)
    Next k
    BuscarDistintas pid, lastR, lastC, True
    BuscarDistintas pid, lastR, lastC, False
    BuscarPegados pid, lastR, lastC
    gNForm = gNForm + nForm: gNPat = gNPat + nPat: gNPatGen = gNPatGen + nGen

    ' linea de inventario
    inv = AliasHoja(idx) & " | " & TextoVisible(ws.Visible) & " | rango usado " & ur.Address(False, False) & _
        " | contenido hasta " & ColLetra(lastC) & lastR & " (" & lastR & " filas x " & lastC & " col.)" & _
        " | formulas " & nForm & " (" & nGen & " patrones)" & _
        " | constantes: " & nNum & " num., " & nTxt & " texto | celdas con error " & nErr & _
        " | ocultas: " & ocultasF & " filas, " & ocultasC & " col."
    If nTab > 0 Then inv = inv & " | tablas " & nTab
    If nPiv > 0 Then inv = inv & " | tablas dinamicas " & nPiv
    If ws.ChartObjects.Count > 0 Then inv = inv & " | graficos " & ws.ChartObjects.Count
    inv = inv & " | validaciones " & ContarValidaciones(ws) & " celdas | formatos cond. " & ContarFormatosCondicionales(ws)
    If ws.ProtectContents Then inv = inv & " | protegida"
    gInv(idx) = inv

    ' detalle
    det = "--- " & AliasHoja(idx) & " (" & TextoVisible(ws.Visible) & ") ---"
    filaEnc = 0: mejor = 1
    For r = 1 To FILAS_ENC
        If encN(r) > mejor Then
            filaEnc = r: mejor = encN(r)
        End If
    Next r
    If filaEnc > 0 Then
        det = det & vbCrLf & "Encabezados probables (fila " & filaEnc & "): " & Encabezados(ws, filaEnc, lastC)
    Else
        det = det & vbCrLf & "Encabezados: no se detecta una fila de encabezados en las primeras " & FILAS_ENC & " filas."
    End If
    If nGen > 0 Then
        det = det & vbCrLf & "Patrones de formula mas repetidos (celdas | ejemplo | patron generalizado R1C1):" & _
            TopPatrones(nGen, genN, genTxt, genCelda)
    Else
        det = det & vbCrLf & "Sin formulas."
    End If
    det = det & TextoSenales()
    gDet(idx) = det
End Sub

Private Function TopPatrones(ByVal nGen As Long, genN() As Double, genTxt() As String, genCelda() As String) As String
    Dim usado() As Boolean, j As Long, k As Long, mejor As Long, mejorN As Double, tope As Long, res As String
    ReDim usado(1 To nGen)
    tope = TOP_PATRONES
    If nGen < tope Then tope = nGen
    For j = 1 To tope
        mejor = 0: mejorN = -1
        For k = 1 To nGen
            If Not usado(k) And genN(k) > mejorN Then
                mejor = k: mejorN = genN(k)
            End If
        Next k
        usado(mejor) = True
        res = res & vbCrLf & "  " & genN(mejor) & " | " & genCelda(mejor) & " | " & Corta(genTxt(mejor), LARGO_PATRON)
    Next j
    If nGen > tope Then res = res & vbCrLf & "  (+" & (nGen - tope) & " patrones menos frecuentes)"
    TopPatrones = res
End Function

Private Function Encabezados(ws As Object, ByVal fila As Long, ByVal lastC As Long) As String
    Dim nC As Long, c As Long, fa As Variant, va As Variant, res As String, t As String, n As Long
    nC = lastC
    If nC > MAX_COLS_ENC Then nC = MAX_COLS_ENC
    If nC = 1 Then
        ReDim fa(1 To 1, 1 To 1): ReDim va(1 To 1, 1 To 1)
        fa(1, 1) = ws.Cells(fila, 1).FormulaR1C1: va(1, 1) = ws.Cells(fila, 1).Value2
    Else
        fa = ws.Range(ws.Cells(fila, 1), ws.Cells(fila, nC)).FormulaR1C1
        va = ws.Range(ws.Cells(fila, 1), ws.Cells(fila, nC)).Value2
    End If
    For c = 1 To nC
        t = ""
        If Left$(CStr(fa(1, c)), 1) = "=" Then
            t = "(formula)"
        ElseIf VarType(va(1, c)) = vbString Then
            t = EncabezadoSeguro(CStr(va(1, c)), "<generico>")
        ElseIf Not IsEmpty(va(1, c)) Then
            t = "<numero o fecha>"
        End If
        If Len(t) > 0 Then
            If n > 0 Then res = res & " | "
            res = res & ColLetra(c) & ": " & t
            n = n + 1
        End If
    Next c
    If lastC > nC Then res = res & " | (+" & (lastC - nC) & " columnas no listadas)"
    Encabezados = res
End Function

' Formulas distintas a la dominante en una columna (porColumna) o en una fila
Private Sub BuscarDistintas(pid() As Long, ByVal lastR As Long, ByVal lastC As Long, ByVal porColumna As Boolean)
    Dim a As Long, b As Long, nA As Long, nB As Long, v As Long, tot As Long, sen As Long
    Dim cnt As Object, key As Variant, dom As Long, domN As Long, ini As Long, fin As Long, runPid As Long
    If porColumna Then
        nA = lastC: nB = lastR: sen = S_DISTCOL
    Else
        nA = lastR: nB = lastC: sen = S_DISTFILA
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
                            If ini > 0 Then AddSen sen, Rango(a, ini, fin, porColumna), 1
                            ini = b: fin = b: runPid = v
                        End If
                    End If
                Next b
                If ini > 0 Then AddSen sen, Rango(a, ini, fin, porColumna), 1
            End If
        End If
    Next a
End Sub

Private Function Rango(ByVal a As Long, ByVal ini As Long, ByVal fin As Long, ByVal porColumna As Boolean) As String
    If porColumna Then
        Rango = ColLetra(a) & ini
        If fin > ini Then Rango = Rango & ":" & ColLetra(a) & fin
    Else
        Rango = ColLetra(ini) & a
        If fin > ini Then Rango = Rango & ":" & ColLetra(fin) & a
    End If
End Function

' Numeros fijos en medio de una columna de formulas (posible valor pegado)
Private Sub BuscarPegados(pid() As Long, ByVal lastR As Long, ByVal lastC As Long)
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
                                If ini > 0 Then AddSen S_PEGADO, Rango(c, ini, fin, True), 1
                                ini = r: fin = r
                            End If
                        End If
                    Next r
                    If ini > 0 Then AddSen S_PEGADO, Rango(c, ini, fin, True), 1
                End If
            End If
        End If
    Next c
End Sub

'------------------------------------------------------------------------------
' Generalizacion de formulas
'------------------------------------------------------------------------------
' Devuelve la formula sin textos, sin numeros no genericos, con alias de hojas,
' tablas y nombres, sin libros externos y con columnas de tabla genericas.
' hojas: recibe los indices de las hojas citadas. nRefExt / nNum: recuentos.
Private Function Generalizar(ByVal s As String, hojas As Object, ByRef nRefExt As Long, ByRef nNum As Long) As String
    Dim m As Object, mc As Object, res As String, pos As Long, nm As String, partes As Variant, j As Long
    Dim t As String, prev As String, sig As String, rep As String, hold() As String, nHold As Long
    ReDim hold(0 To 0)
    nRefExt = 0: nNum = 0
    If InStr(s, """") > 0 Then s = reTxt.Replace(s, "<txt>")

    ' 1) referencias entre comillas: otro libro, hoja o rango 3D
    If InStr(s, "'") > 0 Then
        res = "": pos = 1
        For Each m In reSheetQ.Execute(s)
            nm = Replace(m.SubMatches(0), "''", "'")
            res = res & Mid$(s, pos, m.FirstIndex + 1 - pos)
            If InStr(nm, "[") > 0 Then
                res = res & "<externo>!": nRefExt = nRefExt + 1
            Else
                partes = Split(nm, ":")
                For j = LBound(partes) To UBound(partes)
                    If j > LBound(partes) Then res = res & ":"
                    res = res & MarcaHoja(CStr(partes(j)), hojas)
                Next j
                res = res & "!"
            End If
            pos = m.FirstIndex + m.Length + 1
        Next m
        s = res & Mid$(s, pos)
    End If

    ' 2) otro libro sin comillas: [Libro.xlsx]Hoja!  [1]Hoja!
    If InStr(s, "]") > 0 Then
        Set mc = reExtU.Execute(s)
        If mc.Count > 0 Then
            nRefExt = nRefExt + mc.Count
            s = reExtU.Replace(s, "<externo>!")
        End If
    End If

    ' 3) hojas sin comillas
    If InStr(s, "!") > 0 Then
        res = "": pos = 1
        For Each m In reSheetU.Execute(s)
            res = res & Mid$(s, pos, m.FirstIndex + 1 - pos) & m.SubMatches(0) & MarcaHoja(CStr(m.SubMatches(1)), hojas) & "!"
            pos = m.FirstIndex + m.Length + 1
        Next m
        s = res & Mid$(s, pos)
    End If

    ' 4) corchetes no numericos = columnas de tabla (los de R1C1 son numericos)
    If InStr(s, "[") > 0 Then
        res = "": pos = 1
        For Each m In reBr.Execute(s)
            t = Mid$(m.Value, 2, Len(m.Value) - 2)
            res = res & Mid$(s, pos, m.FirstIndex + 1 - pos)
            If reEntero.Test(t) Then
                res = res & m.Value
            ElseIf nHold < PH_TAM Then
                nHold = nHold + 1
                ReDim Preserve hold(0 To nHold)
                hold(nHold) = "[" & ColumnaSegura(t) & "]"
                res = res & ChrW(PH_HOLD + nHold)
            Else
                res = res & "[<col>]"
            End If
            pos = m.FirstIndex + m.Length + 1
        Next m
        s = res & Mid$(s, pos)
    End If

    ' 5) tablas y nombres definidos
    res = "": pos = 1
    For Each m In reToken.Execute(s)
        nm = m.Value: rep = ""
        prev = ""
        If m.FirstIndex > 0 Then prev = Mid$(s, m.FirstIndex, 1)
        sig = Mid$(s, m.FirstIndex + m.Length + 1, 1)
        If prev <> "<" And sig <> "(" Then
            If gTablaIdx.Exists(nm) Then
                If gTablaIdx(nm) <= PH_TAM Then rep = ChrW(PH_TABLA + gTablaIdx(nm)) Else rep = "<tabla>"
                hojas(CLng(gTablaHoja(nm))) = 1
            ElseIf gNombreIdx.Exists(nm) Then
                If gNombreIdx(nm) <= PH_TAM Then rep = ChrW(PH_NOMBRE + gNombreIdx(nm)) Else rep = "<nombre>"
                partes = Split(Trim$(gNombreHojas(nm)), " ")
                For j = LBound(partes) To UBound(partes)
                    If Len(partes(j)) > 0 Then hojas(CLng(partes(j))) = 1
                Next j
            ElseIf nm Like "*#####*" And Not reRCtok.Test(nm) Then
                rep = "<id>"                            ' identificador con 5+ cifras
            End If
        End If
        If Len(rep) > 0 Then
            res = res & Mid$(s, pos, m.FirstIndex + 1 - pos) & rep
            pos = m.FirstIndex + m.Length + 1
        End If
    Next m
    s = res & Mid$(s, pos)

    ' 6) numeros: se conservan 0-31, 100, 360, 365, 366 y 1000; el resto -> <n>
    res = "": pos = 1
    For Each m In reNumTok.Execute(s)
        If Left$(m.Value, 1) Like "#" Then
            prev = ""
            If m.FirstIndex > 0 Then prev = Mid$(s, m.FirstIndex, 1)
            If Not EsIdent(prev) And Not NumeroGenerico(m.Value) Then
                res = res & Mid$(s, pos, m.FirstIndex + 1 - pos) & "<n>"
                pos = m.FirstIndex + m.Length + 1
                nNum = nNum + 1
            End If
        End If
    Next m
    s = res & Mid$(s, pos)

    Generalizar = Expandir(s, hold)
End Function

Private Function MarcaHoja(ByVal nm As String, hojas As Object) As String
    If gHojaIdx.Exists(nm) Then
        hojas(CLng(gHojaIdx(nm))) = 1
        MarcaHoja = ChrW(PH_HOJA + gHojaIdx(nm))
    Else
        MarcaHoja = "<hoja?>"
    End If
End Function

Private Function ColumnaSegura(ByVal t As String) As String
    If Len(t) = 0 Then
        ColumnaSegura = t
    ElseIf Left$(t, 1) = "#" Then
        ColumnaSegura = t                               ' #This Row, #Totals...
    ElseIf Left$(t, 1) = "@" Then
        ColumnaSegura = "@" & ColumnaSegura(Mid$(t, 2))
    Else
        ColumnaSegura = EncabezadoSeguro(t, "<col>")
    End If
End Function

Private Function EsIdent(ByVal ch As String) As Boolean
    Dim code As Long
    If Len(ch) = 0 Then Exit Function
    If ch Like "[A-Za-z0-9_.$]" Then EsIdent = True: Exit Function
    code = AscW(ch)
    If code < 0 Then code = code + 65536
    EsIdent = (code >= 192 And code <= 383)
End Function

Private Function NumeroGenerico(ByVal v As String) As Boolean
    Dim x As Double
    If InStr(v, ".") > 0 Or InStr(1, v, "E", vbTextCompare) > 0 Then Exit Function
    If Len(v) > 4 Then Exit Function
    x = Val(v)
    NumeroGenerico = (x <= 31) Or x = 100 Or x = 360 Or x = 365 Or x = 366 Or x = 1000
End Function

' Sustituye los marcadores por los alias: 'Hoja 03'  'Hoja 01:Hoja 12'  Tabla02  Nombre05
Private Function Expandir(ByVal s As String, hold() As String) As String
    Dim i As Long, n As Long, code As Long, res As String, grupo As String
    n = Len(s): i = 1
    Do While i <= n
        code = CodigoEn(s, i)
        If code > PH_HOJA And code <= PH_HOJA + PH_TAM Then
            grupo = AliasHoja(code - PH_HOJA)
            i = i + 1
            Do While i + 1 <= n
                If Mid$(s, i, 1) <> ":" Then Exit Do
                code = CodigoEn(s, i + 1)
                If code <= PH_HOJA Or code > PH_HOJA + PH_TAM Then Exit Do
                grupo = grupo & ":" & AliasHoja(code - PH_HOJA)
                i = i + 2
            Loop
            res = res & "'" & grupo & "'"
        ElseIf code > PH_TABLA And code <= PH_TABLA + PH_TAM Then
            res = res & AliasTabla(code - PH_TABLA): i = i + 1
        ElseIf code > PH_NOMBRE And code <= PH_NOMBRE + PH_TAM Then
            res = res & AliasNombre(code - PH_NOMBRE): i = i + 1
        ElseIf code > PH_HOLD And code <= PH_HOLD + PH_TAM Then
            res = res & hold(code - PH_HOLD): i = i + 1
        Else
            res = res & Mid$(s, i, 1): i = i + 1
        End If
    Loop
    Expandir = res
End Function

Private Function CodigoEn(ByVal s As String, ByVal i As Long) As Long
    CodigoEn = AscW(Mid$(s, i, 1))
    If CodigoEn < 0 Then CodigoEn = CodigoEn + 65536
End Function

'------------------------------------------------------------------------------
' Encabezados: se muestran solo si todas sus palabras son genericas
'------------------------------------------------------------------------------
Private Function EncabezadoSeguro(ByVal t As String, ByVal generico As String) As String
    Dim norm As String, i As Long, ch As String, pal As String, nPal As Long
    t = Trim$(Replace(Replace(Replace(t, vbCr, " "), vbLf, " "), vbTab, " "))
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    If Len(t) = 0 Then EncabezadoSeguro = "": Exit Function
    If Len(t) > 40 Then GoTo NoSeguro
    norm = SinTildes(LCase$(t)) & " "
    For i = 1 To Len(norm)
        ch = Mid$(norm, i, 1)
        If ch Like "[a-z0-9]" Then
            pal = pal & ch
        Else
            If Len(pal) > 0 Then
                If Not PalabraGenerica(pal) Then GoTo NoSeguro
                nPal = nPal + 1
                pal = ""
            End If
            If Not ch Like "[ /()%.,:;&+*_#=<>-]" Then GoTo NoSeguro
        End If
    Next i
    If nPal = 0 Then GoTo NoSeguro
    EncabezadoSeguro = t
    Exit Function
NoSeguro:
    gNGenerico = gNGenerico + 1
    EncabezadoSeguro = generico
End Function

Private Function PalabraGenerica(ByVal w As String) As Boolean
    If gVocab.Exists(w) Then PalabraGenerica = True: Exit Function
    If w Like "#" Or w Like "##" Or w Like "####" Then PalabraGenerica = True: Exit Function     ' dia, mes, ano
    If w Like "fy##" Or w Like "fy####" Or w Like "cy##" Or w Like "q#" Or w Like "t#" Or w Like "s#" Or w Like "h#" Or w Like "m#" Then
        PalabraGenerica = True: Exit Function
    End If
    If Len(w) > 3 And Right$(w, 2) = "es" Then
        If gVocab.Exists(Left$(w, Len(w) - 2)) Then PalabraGenerica = True: Exit Function
    End If
    If Len(w) > 2 And Right$(w, 1) = "s" Then
        If gVocab.Exists(Left$(w, Len(w) - 1)) Then PalabraGenerica = True: Exit Function
    End If
End Function

Private Function SinTildes(ByVal s As String) As String
    Dim desde As Variant, hasta As Variant, i As Long
    desde = Array(225, 233, 237, 243, 250, 252, 241, 224, 232, 236, 242, 249, 231, 186, 170, 178, 179)
    hasta = Array("a", "e", "i", "o", "u", "u", "n", "a", "e", "i", "o", "u", "c", "o", "a", "2", "3")
    For i = LBound(desde) To UBound(desde)
        s = Replace(s, ChrW(desde(i)), hasta(i))
    Next i
    SinTildes = s
End Function

' Vocabulario generico (sin tildes, en minusculas). Puedes anadir palabras.
Private Sub CargarVocabulario()
    Dim listas As Variant, i As Long, w As Variant
    Set gVocab = NuevoDic(False)
    listas = Array( _
        "a al de del el la las los en por y e o u con sin sobre segun para vs x n no num id ref cod codigo numero version", _
        "total subtotal suma importe monto valor precio coste costo gasto ingreso renta alquiler arrendamiento arrendatario arrendador inquilino propietario", _
        "contrato anexo adenda clausula fecha inicio fin final vencimiento firma efecto duracion plazo preaviso prorroga opcion salida break obligado cumplimiento", _
        "dia mes mensual trimestre trimestral semestre semestral ano anual ejercicio periodo presupuesto presupuestado real forecast previsto prevision estimado estimacion", _
        "desviacion variacion diferencia acumulado ytd mtd budget actual plan superficie metro m2 sba sbr gla nla construida construido util alquilable ocupada ocupado", _
        "ocupacion vacio vacante vacancia disponible planta puesto plaza parking aparcamiento oficina edificio inmueble activo local almacen sede centro ubicacion", _
        "ciudad provincia pais region zona geografia area departamento unidad negocio linea sociedad entidad empresa cliente proveedor tipo clase categoria concepto", _
        "descripcion detalle estado comentario observacion nota iva igic impuesto ibi tasa comunidad servicio suministro mantenimiento limpieza seguridad seguro energia", _
        "electricidad agua capex opex inversion amortizacion depreciacion obra reforma mobiliario fianza garantia aval deposito bonificacion carencia descuento incentivo", _
        "indice ipc actualizacion revision incremento indexacion porcentaje pct interes niif ifrs nic pgc pasivo derecho uso rou cuota pago cobro factura facturacion", _
        "moneda divisa eur euro usd gbp cambio tc unitario cantidad media promedio minimo maximo ratio kpi nombre responsable gestor usuario persona empleado direccion", _
        "enero febrero marzo abril mayo junio julio agosto septiembre setiembre octubre noviembre diciembre ene feb mar abr may jun jul ago sep sept oct nov dic", _
        "january february march april june july august september october november december jan apr aug dec", _
        "rent lease tenant landlord start end date expiry term cost amount variance sqm sqft floor building office city country type status comment description code", _
        "number year month quarter fiscal fy cy service charge tax vat option notice renewal escalation index cpi currency rate fx monthly annual yearly quarterly", _
        "the of and per by to from in on with new old previous prior current next net gross effective headline incentive free fitout fit out count avg average min max sum", _
        "change percent name owner manager user employee address entity company business unit site asset liability payment invoice")
    For i = LBound(listas) To UBound(listas)
        For Each w In Split(listas(i), " ")
            If Len(w) > 0 Then gVocab(CStr(w)) = 1
        Next w
    Next i
End Sub

'------------------------------------------------------------------------------
' Objetos del libro
'------------------------------------------------------------------------------
Private Sub CargarNombres(wb As Workbook)
    Dim nm As Object, ref As String, nombre As String, pos As Long
    Dim hojasRef As Object, key As Variant, lista As String, gen As String, nE As Long, nN As Long
    Dim oculto As Boolean, roto As Boolean, ambito As String, integrado As String
    On Error Resume Next
    ' primero los indices, para que un nombre pueda citar a otro
    For Each nm In wb.Names
        nombre = nm.Name
        pos = InStr(nombre, "!")
        If pos > 0 Then nombre = Mid$(nombre, pos + 1)
        If Left$(nombre, 6) <> "_xlfn." Then
            If Not gNombreIdx.Exists(nombre) Then
                gNombreIdx(nombre) = gNombreIdx.Count + 1
                gNombreHojas(nombre) = ""
            End If
        End If
    Next nm
    For Each nm In wb.Names
        nombre = nm.Name
        pos = InStr(nombre, "!")
        If pos > 0 Then nombre = Mid$(nombre, pos + 1)
        If Left$(nombre, 6) = "_xlfn." Then GoTo Siguiente
        ref = "": ref = nm.RefersToR1C1
        oculto = False: oculto = Not nm.Visible
        roto = (InStr(1, ref, "#REF!", vbTextCompare) > 0)
        ambito = "libro"
        If TypeName(nm.Parent) = "Worksheet" Then ambito = AliasHoja(gHojaIdx(nm.Parent.Name))
        Set hojasRef = NuevoDic(False)
        gen = "": gen = Generalizar(ref, hojasRef, nE, nN)
        lista = ""
        For Each key In hojasRef.Keys
            lista = lista & " " & CStr(key)
        Next key
        gNombreHojas(nombre) = gNombreHojas(nombre) & lista
        gNNombres = gNNombres + 1
        If gNNombres <= MAX_NOMBRES Then
            integrado = ""
            Select Case LCase$(nombre)
                Case "print_area", "print_titles", "_filterdatabase", "criteria", "extract", "consolidate_area"
                    integrado = " [nombre automatico de Excel: " & nombre & "]"
            End Select
            gNombresTxt = gNombresTxt & vbCrLf & "  " & AliasNombre(gNombreIdx(nombre)) & " (ambito " & ambito & ")" & _
                integrado & IIf(oculto, " [oculto]", "") & IIf(roto, " [ROTO]", "") & ": " & Corta(gen, LARGO_PATRON)
        End If
Siguiente:
    Next nm
    If gNNombres > MAX_NOMBRES Then gNombresTxt = gNombresTxt & vbCrLf & "  (+" & (gNNombres - MAX_NOMBRES) & " nombres no listados)"
End Sub

Private Sub TablasDeHoja(ws As Object, ByVal idx As Long)
    Dim lo As Object, cols As String, j As Long
    On Error Resume Next
    For Each lo In ws.ListObjects
        cols = ""
        For j = 1 To lo.ListColumns.Count
            If j > MAX_COLS_ENC Then
                cols = cols & " | (+" & (lo.ListColumns.Count - MAX_COLS_ENC) & " columnas)"
                Exit For
            End If
            If j > 1 Then cols = cols & " | "
            cols = cols & EncabezadoSeguro(lo.ListColumns(j).Name, "<generico>")
        Next j
        gNTablas = gNTablas + 1
        gTablasTxt = gTablasTxt & vbCrLf & "  " & AliasTabla(gTablaIdx(lo.Name)) & " en " & AliasHoja(idx) & _
            ", rango " & lo.Range.Address(False, False) & ", " & lo.ListColumns.Count & " columnas: " & cols
    Next lo
End Sub

Private Function PivotsDeHoja(ws As Object, ByVal idx As Long) As Long
    Dim pt As Object, src As String, ubic As String, origen As String, hojasRef As Object, key As Variant
    Dim nE As Long, nN As Long
    On Error Resume Next
    For Each pt In ws.PivotTables
        src = "": src = CStr(pt.SourceData)
        ubic = "": ubic = pt.TableRange1.Address(False, False)
        Set hojasRef = NuevoDic(False)
        If Len(src) = 0 Then
            origen = "externo o modelo de datos"
        Else
            origen = Generalizar("=" & src, hojasRef, nE, nN)
            If Left$(origen, 1) = "=" Then origen = Mid$(origen, 2)
            For Each key In hojasRef.Keys
                If CLng(key) <> idx Then SumarDep idx, CLng(key), 1
            Next key
            If nE > 0 Then gExt(idx) = gExt(idx) + 1
        End If
        gNPivots = gNPivots + 1
        PivotsDeHoja = PivotsDeHoja + 1
        gPivotsTxt = gPivotsTxt & vbCrLf & "  " & AliasHoja(idx) & ", ubicacion " & ubic & ", origen: " & Corta(origen, LARGO_PATRON)
    Next pt
End Function

Private Function ContarValidaciones(ws As Object) As Variant
    On Error GoTo NoSe
    ContarValidaciones = ws.Cells.SpecialCells(xlCellTypeAllValidation).Count
    Exit Function
NoSe:
    ContarValidaciones = 0
End Function

Private Function ContarFormatosCondicionales(ws As Object) As Variant
    On Error GoTo NoSe
    ContarFormatosCondicionales = ws.Cells.FormatConditions.Count
    Exit Function
NoSe:
    ContarFormatosCondicionales = "?"
End Function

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

'------------------------------------------------------------------------------
' Informe
'------------------------------------------------------------------------------
' Unidades de texto en orden; una unidad no se parte salvo que no quepa en un bloque
Private Function ConstruirUnidades(wb As Workbook, ByVal n As Long) As Collection
    Dim u As New Collection, t As String, i As Long, key As Variant, partes As Variant
    Dim nVis As Long, nOcu As Long, nMuy As Long, lee As Object, leida As Object, aisladas As String
    Dim desde As Long, hasta As Long, links As Variant, nLinks As Long, nCon As Long, nPQ As Long, nAlAbrir As Long

    For i = 1 To n
        Select Case gVis(i)
            Case -1: nVis = nVis + 1
            Case 0: nOcu = nOcu + 1
            Case Else: nMuy = nMuy + 1
        End Select
    Next i
    On Error Resume Next
    links = Empty: links = wb.LinkSources(xlExcelLinks)
    If IsArray(links) Then nLinks = UBound(links) - LBound(links) + 1
    ContarConexiones wb, nCon, nPQ, nAlAbrir
    On Error GoTo 0

    t = "DESCRIPCION ESTRUCTURAL INICIAL DE UN LIBRO EXCEL (generada por macro el " & Format(Now, "yyyy-mm-dd") & ")" & vbCrLf & _
        "AVISO: es una descripcion automatica de la estructura. No es una auditoria: ni la estructura ni las formulas han sido verificadas." & vbCrLf & _
        "Contiene: alias de hojas, visibilidad, rangos, dimensiones, encabezados genericos, recuentos y patrones de formula generalizados." & vbCrLf & _
        "No contiene: valores de celdas, resultados calculados, filas de datos, nombres reales de hojas, tablas o nombres definidos, rutas ni vinculos externos." & vbCrLf & _
        "ALIAS: los asigna la macro por orden de pestana (Hoja 01, Hoja 02...; Tabla01...; Nombre01...). El usuario puede anotar en su equipo que hoja real corresponde a cada alias; esa correspondencia NO se pega en el chat." & vbCrLf & _
        "NOTACION: formulas en estilo R1C1 (RC[-1] = misma fila, una columna a la izquierda; R5C3 = fila 5, columna 3 fijas). " & _
        "<txt> = texto eliminado; <n> = numero eliminado (se conservan 0-31, 100, 360, 365, 366 y 1000); <externo> = referencia a otro libro; " & _
        "<col> / <generico> = nombre de columna o encabezado sustituido por no ser generico; <id> = identificador con 5 o mas cifras; <hoja?> = hoja que no existe en el libro." & vbCrLf & vbCrLf & _
        "RESUMEN" & vbCrLf & _
        "Hojas: " & n & " (" & nVis & " visibles, " & nOcu & " ocultas, " & nMuy & " muy ocultas)" & vbCrLf & _
        "Formulas: " & gNForm & " | patrones distintos: " & gNPat & " (" & gNPatGen & " tras generalizar, sumando todas las hojas)" & vbCrLf & _
        "Tablas: " & gNTablas & " | tablas dinamicas: " & gNPivots & " | nombres definidos: " & gNNombres & vbCrLf & _
        "Libros externos vinculados: " & nLinks & " | conexiones de datos: " & nCon & " (Power Query: " & nPQ & ", se actualizan al abrir: " & nAlAbrir & ")" & vbCrLf & _
        "Codigo VBA en el libro: " & TieneMacros(wb) & vbCrLf & _
        "Encabezados o columnas sustituidos por <generico>/<col>: " & gNGenerico
    u.Add t

    t = "INVENTARIO DE HOJAS (una linea por hoja, en orden de pestana)"
    For i = 1 To n
        t = t & vbCrLf & gInv(i)
    Next i
    u.Add t

    Set lee = NuevoDic(False): Set leida = NuevoDic(False)
    For Each key In gDeps.Keys
        partes = Split(key, "|")
        desde = CLng(partes(0)): hasta = CLng(partes(1))
        If Len(lee(desde)) > 0 Then lee(desde) = lee(desde) & ", "
        lee(desde) = lee(desde) & AliasHoja(hasta) & " (" & gDeps(key) & " celdas)"
        leida(hasta) = 1
    Next key
    t = "DEPENDENCIAS ENTRE HOJAS (que hoja lee datos de cual; celdas con formula que la citan)"
    For i = 1 To n
        If Len(lee(i)) > 0 Or gExt(i) > 0 Then
            t = t & vbCrLf & AliasHoja(i) & " lee de: " & IIf(Len(lee(i)) > 0, lee(i), "ninguna otra hoja")
            If gExt(i) > 0 Then t = t & " | celdas con referencia a otro libro: " & gExt(i)
        End If
        If Len(lee(i)) = 0 And gExt(i) = 0 And Not leida.Exists(i) Then
            If Len(aisladas) > 0 Then aisladas = aisladas & ", "
            aisladas = aisladas & AliasHoja(i)
        End If
    Next i
    t = t & vbCrLf & "Sin referencias de formula hacia ni desde otras hojas (pueden usarse a mano, por macros o por consultas; no implica que sobren): " & _
        IIf(Len(aisladas) > 0, aisladas, "ninguna")
    u.Add t

    u.Add "OBJETOS DEL LIBRO" & vbCrLf & "Nombres definidos (alias, ambito y a que apuntan, generalizado):" & IIf(Len(gNombresTxt) > 0, gNombresTxt, " ninguno")
    u.Add "Tablas (alias, hoja, rango, encabezados genericos):" & IIf(Len(gTablasTxt) > 0, gTablasTxt, " ninguna") & vbCrLf & _
        "Tablas dinamicas (hoja, ubicacion, origen):" & IIf(Len(gPivotsTxt) > 0, gPivotsTxt, " ninguna")

    For i = 1 To n
        u.Add "DETALLE POR HOJA" & vbCrLf & gDet(i)
    Next i
    Set ConstruirUnidades = u
End Function

Private Sub ContarConexiones(wb As Workbook, ByRef nCon As Long, ByRef nPQ As Long, ByRef nAlAbrir As Long)
    Dim cn As Object, wbo As Object, t As String, b As Boolean, q As Long
    On Error Resume Next
    For Each cn In wb.Connections
        nCon = nCon + 1
        t = "": t = cn.OLEDBConnection.Connection
        If InStr(1, t, "Mashup", vbTextCompare) > 0 Then nPQ = nPQ + 1
        b = False: b = cn.OLEDBConnection.RefreshOnFileOpen
        If b Then nAlAbrir = nAlAbrir + 1
    Next cn
    Set wbo = wb                      ' enlace tardio: Queries no existe en Excel 2013
    q = -1: q = wbo.Queries.Count
    If q > nPQ Then nPQ = q
End Sub

Private Function EscribirBloques(ByVal carpeta As String, u As Collection) As Long
    Dim cuerpos As New Collection, actual As String, x As Variant, lineas As Variant, j As Long
    Dim i As Long, total As Long, f As Integer
    For Each x In u
        If Len(actual) > 0 And Len(actual) + Len(x) + 4 > MAX_CHARS_BLOQUE Then
            cuerpos.Add actual: actual = ""
        End If
        If Len(x) + 4 > MAX_CHARS_BLOQUE Then
            lineas = Split(x, vbCrLf)
            For j = LBound(lineas) To UBound(lineas)
                If Len(actual) > 0 And Len(actual) + Len(lineas(j)) + 2 > MAX_CHARS_BLOQUE Then
                    cuerpos.Add actual: actual = "(continuacion)"
                End If
                If Len(actual) > 0 Then actual = actual & vbCrLf
                actual = actual & Left$(lineas(j), MAX_CHARS_BLOQUE - 200)
            Next j
        Else
            If Len(actual) > 0 Then actual = actual & vbCrLf & vbCrLf
            actual = actual & x
        End If
    Next x
    If Len(actual) > 0 Then cuerpos.Add actual
    total = cuerpos.Count
    For i = 1 To total
        f = FreeFile
        Open carpeta & "\" & NombreBloque(i, total) For Output As #f
        Print #f, "=== INFORME ESTRUCTURAL - BLOQUE " & Format(i, "00") & " de " & Format(total, "00") & " ==="
        Print #f, "(Descripcion estructural inicial, no auditada. Pegar tal cual en el chat del proyecto.)"
        Print #f, ""
        Print #f, cuerpos(i)
        Print #f, ""
        If i < total Then
            Print #f, "=== FIN DEL BLOQUE " & Format(i, "00") & " de " & Format(total, "00") & " (sigue el bloque " & Format(i + 1, "00") & ") ==="
        Else
            Print #f, "=== FIN DEL BLOQUE " & Format(i, "00") & " de " & Format(total, "00") & " (ultimo bloque) ==="
        End If
        Close #f
    Next i
    EscribirBloques = total
End Function

Private Sub EscribirCorrespondencias(ByVal carpeta As String, wb As Workbook)
    Dim f As Integer, i As Long, key As Variant
    f = FreeFile
    Open carpeta & "\NO_PEGAR_correspondencia_alias.txt" For Output As #f
    Print #f, "NO PEGAR EN EL CHAT. Correspondencia entre alias y nombres reales, solo para uso local."
    Print #f, ""
    Print #f, "HOJAS"
    For i = 1 To wb.Sheets.Count
        Print #f, AliasHoja(i) & " = " & wb.Sheets(i).Name
    Next i
    Print #f, ""
    Print #f, "TABLAS"
    For Each key In gTablaIdx.Keys
        Print #f, AliasTabla(gTablaIdx(key)) & " = " & key
    Next key
    Print #f, ""
    Print #f, "NOMBRES DEFINIDOS"
    For Each key In gNombreIdx.Keys
        Print #f, AliasNombre(gNombreIdx(key)) & " = " & key
    Next key
    Close #f
End Sub

Private Function CarpetaSalida() As String
    Dim raiz As String, c As String
    raiz = Environ$("LOCALAPPDATA")
    If Len(raiz) = 0 Then raiz = Environ$("TEMP")
    raiz = raiz & "\InformeEstructuraExcel"
    If Len(Dir$(raiz, vbDirectory)) = 0 Then MkDir raiz
    c = raiz & "\Informe_" & Format(Now, "yyyymmdd_hhnnss")
    MkDir c
    CarpetaSalida = c
End Function

Private Function NombreBloque(ByVal i As Long, ByVal total As Long) As String
    NombreBloque = "Bloque_" & Format(i, "00") & "_de_" & Format(total, "00") & ".txt"
End Function

Private Function TextoSenales() As String
    Dim k As Long, res As String, nombres As Variant
    nombres = Array("", _
        "Referencias rotas (#REF!) en formulas (celdas)", _
        "Formulas que citan otro libro (celdas)", _
        "Celdas cuyo valor guardado es un error (#N/A, #DIV/0!...)", _
        "Funciones volatiles: INDIRECT, OFFSET, TODAY, NOW... (celdas)", _
        "IFERROR/IFNA, pueden ocultar errores (celdas)", _
        "Numeros escritos dentro de la formula, eliminados como <n> (celdas)", _
        "Referencias a columnas o filas completas (celdas)", _
        "Formula distinta a la dominante de su columna (tramos)", _
        "Formula distinta a la dominante de su fila (tramos)", _
        "Numero fijo entre formulas de una columna, posible valor pegado (tramos)", _
        "Rango usado inflado", _
        "Hoja analizada solo en parte")
    For k = 1 To N_SEN
        If senN(k) > 0 Then
            res = res & vbCrLf & "  - " & nombres(k)
            If k <> S_INFLADO And k <> S_PARCIAL Then res = res & ": " & senN(k)
            If Len(senLoc(k)) > 0 Then res = res & " | " & senLoc(k)
            If senNLoc(k) > MAX_UBIC Then res = res & ", ..."
        End If
    Next k
    If Len(res) = 0 Then
        TextoSenales = vbCrLf & "Senales para revisar: ninguna detectada por la macro."
    Else
        TextoSenales = vbCrLf & "Senales para revisar (indicios automaticos, no errores confirmados):" & res
    End If
End Function

Private Sub AddSen(ByVal k As Long, ByVal ubic As String, ByVal n As Double)
    senN(k) = senN(k) + n
    senNLoc(k) = senNLoc(k) + 1
    If senNLoc(k) <= MAX_UBIC Then
        If Len(senLoc(k)) > 0 Then senLoc(k) = senLoc(k) & ", "
        senLoc(k) = senLoc(k) & ubic
    End If
End Sub

Private Sub SumarDep(ByVal desde As Long, ByVal hasta As Long, ByVal n As Double)
    Dim key As String
    key = desde & "|" & hasta
    gDeps(key) = gDeps(key) + n
End Sub

Private Function TieneMacros(wb As Workbook) As String
    On Error GoTo NoSe
    TieneMacros = IIf(wb.HasVBProject, "si", "no")
    Exit Function
NoSe:
    TieneMacros = "desconocido"
End Function

'------------------------------------------------------------------------------
' Utilidades
'------------------------------------------------------------------------------
Private Function AliasHoja(ByVal i As Long) As String
    AliasHoja = "Hoja " & Format(i, "00")
End Function

Private Function AliasTabla(ByVal i As Long) As String
    AliasTabla = "Tabla" & Format(i, "00")
End Function

Private Function AliasNombre(ByVal i As Long) As String
    AliasNombre = "Nombre" & Format(i, "00")
End Function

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

Private Function RegexDisponible() As Boolean
    Dim re As Object
    On Error GoTo Fin
    Set re = CreateObject("VBScript.RegExp")
    RegexDisponible = Not re Is Nothing
Fin:
End Function

Private Sub IniciarRegex()
    Dim L As String, LD As String
    ' letras latinas con tilde: U+00C0 a U+017F (con ChrW para que el archivo sea ASCII)
    L = "A-Za-z_" & ChrW(192) & "-" & ChrW(383)
    LD = "A-Za-z0-9_." & ChrW(192) & "-" & ChrW(383)
    Set reTxt = NuevaRe("""(?:[^""]|"""")*""")
    Set reSheetQ = NuevaRe("'((?:[^']|'')+)'!")
    Set reSheetU = NuevaRe("(^|[=(,+\-*/&^<>:;{\s])([" & L & "][" & LD & "]*)!")
    Set reExtU = NuevaRe("\[[^\[\]]+\][^\s!'\[\]()+\-*/,;:=&^<>]*!")
    Set reBr = NuevaRe("\[[^\[\]]*\]")
    Set reEntero = NuevaRe("^-?[0-9]+$")
    Set reRCtok = NuevaRe("^(R[0-9]*C[0-9]*|R[0-9]+|C[0-9]+)$")
    Set reToken = NuevaRe("[" & L & "\\][" & LD & "]*")
    Set reNumTok = NuevaRe("R(\[-?[0-9]+\]|[0-9]+)?C(\[-?[0-9]+\]|[0-9]+)?|R(\[-?[0-9]+\]|[0-9]+)|C(\[-?[0-9]+\]|[0-9]+)|[0-9]+(\.[0-9]+)?(E[+-]?[0-9]+)?")
    Set reVol = NuevaRe("(^|[^A-Za-z0-9_])(INDIRECT|OFFSET|NOW|TODAY|RAND|RANDBETWEEN|CELL|INFO)\(", True)
    Set reIfErr = NuevaRe("(^|[^A-Za-z0-9_])(IFERROR|IFNA)\(", True)
    Set reColEntera = NuevaRe("(^|[^\]0-9R])C(\[-?[0-9]+\]|[0-9]+)?:C(\[-?[0-9]+\]|[0-9]+)?(?![0-9\[])")
    Set reFilaEntera = NuevaRe("(^|[^\]0-9C])R(\[-?[0-9]+\]|[0-9]+)?:R(\[-?[0-9]+\]|[0-9]+)?(?![0-9\[C])")
End Sub

Private Function Corta(ByVal s As String, ByVal n As Long) As String
    If Len(s) > n Then Corta = Left$(s, n) & "..." Else Corta = s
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
        Case -1: TextoVisible = "visible"
        Case 0: TextoVisible = "oculta"
        Case 2: TextoVisible = "muy oculta"
        Case Else: TextoVisible = CStr(v)
    End Select
End Function
