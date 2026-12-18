using System.Globalization;
using System.Text;

namespace ExcelTurboRunner.Core.Solver;

/// <summary>每个副本注入独立标准模块。只在抓环和诊断时调用宿主，数值计算留在 Excel 进程内。</summary>
public static class FixedPointAccelerator
{
    public const string ModuleName = "ModTurboSolver";
    public const double RelativeTolerance = 1E-14;
    public const int NativeBudget = 2000;
    public const int NativeBatch = 200;
    public const int StepLimit = 100;
    public const int StagnationLimit = 8;
    public const int ImprovementPercent = 5;
    public const int OrbitLimit = 12;
    public const int MaxPeriod = 6;
    internal static string IterationProgress(string module) =>
        module.Replace("Private Const reportByIteration As Boolean = False",
                       "Private Const reportByIteration As Boolean = True",StringComparison.Ordinal);

    private const string ProgressCode = """
        Private Const reportByIteration As Boolean = False
        Private completedSteps As Double
        Private lastConvergence As Long

        Private lastPulse As Date
        Public Sub CompletedIteration()
            completedSteps = completedSteps + 1
            Pulse True
        End Sub
        Private Sub StepCompleted(ByVal iterations As Long)
            If Not reportByIteration Then completedSteps = completedSteps + 1
            If iterations > 0 Then lastConvergence = iterations
            Pulse True
        End Sub

        Private Sub Pulse(ByVal forceWrite As Boolean)
            Dim handle As Integer, file As String
            If Not forceWrite And lastPulse > Now - 2# / 86400# Then Exit Sub
            lastPulse = Now
            On Error GoTo Unavailable
            file = ThisWorkbook.Path & "\" & Left$(ThisWorkbook.Name, InStrRev(ThisWorkbook.Name, ".")) & "progress"
            handle = FreeFile
            Open file For Output As #handle
            Print #handle, CStr(completedSteps) & "," & CStr(lastConvergence)
            Close #handle
            Exit Sub
        Unavailable:
            On Error Resume Next
            If handle <> 0 Then Close #handle
        End Sub
        """;
    internal static string NativeProgressModule => $$"""
        Option Explicit
        Option Private Module
        {{ProgressCode}}
        Public Sub TurboCalculate()
            Application.Calculate
            StepCompleted 0
        End Sub
        """;
    public static string GenerateModule(IReadOnlyList<TearCellInfo> cells, int maxIterations, double maxChange,
        int? originalMaxIterations = null, double? originalMaxChange = null,
        IReadOnlyList<string>? deferredSheets = null, bool independent = false)
    {
        if (cells.Count > HybridCycleDetector.MaxTearCells)
            throw new ArgumentOutOfRangeException(nameof(cells));
        if (maxIterations <= 0 || originalMaxIterations is <= 0 || !(maxChange > 0) || !double.IsFinite(maxChange))
            throw new ArgumentException("迭代次数和收敛误差必须为正数。");
        double replayTolerance = originalMaxChange is > 0 && double.IsFinite(originalMaxChange.Value)
            ? originalMaxChange.Value : maxChange;
        static string SheetName(string name) => string.Join(" & ", name.Select(c => $"ChrW({(int)c})"));
        var deferred = (deferredSheets ?? []).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        // Split initializers so a large workbook doesn't exceed VBA's per-procedure size limit.
        var bindPages = new StringBuilder();
        var pageCalls = new StringBuilder();
        for (int i = 0; i < deferred.Length; i++)
        {
            if (i % 32 == 0)
            {
                pageCalls.AppendLine($"    DeferGroup{i/32}");
                bindPages.AppendLine($"Private Sub DeferGroup{i/32}()");
            }
            bindPages.AppendLine($"    Set laterPages({i+1}) = ThisWorkbook.Worksheets({SheetName(deferred[i])})");
            if (i % 32 == 31 || i + 1 == deferred.Length) bindPages.AppendLine("End Sub");
        }
        var bind = new StringBuilder();
        var batches = new StringBuilder();
        for (int i = 0; i < cells.Count; ++i)
        {
            if (i % 32 == 0)
            {
                batches.AppendLine($"    BindGroup{i / 32}");
                bind.AppendLine($"Private Sub BindGroup{i / 32}()");
            }
            var t = cells[i];
            if (t.ShadowRow != i + 1) throw new ArgumentException("影子表行顺序错误。");
            // 用 ChrW 避免 VBA 工程代码页无法表示工作表名。
            string sheet = SheetName(t.Cell.Sheet);
            bind.AppendLine($"    Set driver({i + 1}) = ThisWorkbook.Worksheets({sheet}).Range(\"{t.Cell.Address}\")");
            if (t.UseFormula2) bind.AppendLine($"    modern({i + 1}) = True");
            if (i % 32 == 31 || i + 1 == cells.Count) bind.AppendLine("End Sub");
        }
        return $$"""
        Option Explicit
        Option Private Module
        Private Declare PtrSafe Function ReadCounter Lib "kernel32" Alias "QueryPerformanceCounter" (ByRef value As Currency) As Long
        Private Declare PtrSafe Function ReadFrequency Lib "kernel32" Alias "QueryPerformanceFrequency" (ByRef value As Currency) As Long
        Private needCold As Boolean, confirmedMap As Boolean
        Private tickHz As Currency, writeTicks As Currency, calcTicks As Currency
        Private timedRounds As Double, avoidedWrites As Double, coldRestarts As Double
        Private Const capacity As Long = {{HybridCycleDetector.MaxTearCells}}
        Private n As Long, monitor As Object, MaxFinalResidual As Double, noCycle As Double
        Private Const depth As Long = 5
        Private Const tolerance As Double = {{maxChange.ToString("E16", CultureInfo.InvariantCulture)}}
        Private Const relativeTolerance As Double = {{RelativeTolerance.ToString("E16", CultureInfo.InvariantCulture)}}
        Private Const nativeLimit As Long = {{maxIterations}}
        Private Const replayLimit As Long = {{originalMaxIterations ?? maxIterations}}
        Private Const replayChange As Double = {{replayTolerance.ToString("E16", CultureInfo.InvariantCulture)}}
        Private Const canonicalSeed As Boolean = {{(independent ? "True" : "False")}}
        Private Const deferredCount As Long = {{deferred.Length}}
        Private laterPages(1 To {{Math.Max(1, deferred.Length)}}) As Object
        Private paused(1 To {{Math.Max(1, deferred.Length)}}) As Boolean
        Private onSheet(1 To capacity) As Double, synchronized As Boolean
        Private Const nativeBudget As Long = {{NativeBudget}}
        Private Const nativeBatch As Long = {{NativeBatch}}
        Private Const stepLimit As Long = {{StepLimit}}
        Private Const stallLimit As Long = {{StagnationLimit}}
        Private Const progressFactor As Double = {{((100 - ImprovementPercent) / 100.0).ToString("0.00", CultureInfo.InvariantCulture)}}#
        Private Const orbitLimit As Long = {{OrbitLimit}}
        Private Const maxPeriod As Long = {{MaxPeriod}}
        Private smoothing As Boolean
        Private smoothFlag(1 To capacity) As Boolean, xSmooth(1 To capacity) As Double, seedNext(1 To capacity) As Double
        Private orbitCaughtCount As Double, peakPeriod As Long, peakOrbitSteps As Long, worstOrbitResidual As Double
        Private driver(1 To capacity) As Object, modern(1 To capacity) As Boolean
        Private shadow As Object, truthRange As Object, smoothRange As Object
        Private blocks(1 To capacity) As Object, blockCount As Long, blockSize(1 To capacity) As Long
        ' Cache at most one contiguous vertical span per starting anchor.
        Private writeSpan(1 To capacity) As Object, spanLength(1 To capacity) As Long
        Private nextIndex(1 To capacity) As Long, firstIndex(1 To capacity) As Long, blockWidth(1 To capacity) As Long
        Private bestX(1 To capacity) As Double, bestRaw As Double, nativeUsed As Boolean, nativeCount As Double
        Private templateX(1 To capacity) As Double, divergence As String
        Private steps As Long, staleSteps As Long, bestResidual As Double, withinTolerance As Boolean
        Private bestNext(1 To capacity) As Double, initialRatio As Double, bestRatio As Double
        Private worstCell As Long, lastRaw As Double
        Private maxRelative As Double, maxRatio As Double
        Private totalCalls As Double, converged As Double, successSteps As Double, peakSteps As Long
        {{ProgressCode}}

        Public Function TurboReport() As Variant
            ' Return the numerator and denominator for a weighted mean across workers.
            TurboReport = Array(totalCalls, converged, successSteps, peakSteps, nativeCount, 0, 0, _
                                orbitCaughtCount, peakPeriod, peakOrbitSteps, worstOrbitResidual, _
                                n, MaxFinalResidual, noCycle, timedRounds, CDbl(writeTicks) / tickHz, _
                                CDbl(calcTicks) / tickHz, avoidedWrites, coldRestarts)
        End Function

        Public Sub TurboInit(ByVal observer As Object)
            Set monitor = observer
            If ReadFrequency(tickHz) = 0 Then Err.Raise 5, , "Timing frequency unavailable"
            n = {{cells.Count}}
            If n > 0 Then BindCells
        {{pageCalls}}
        End Sub

        {{bindPages}}
        Private Sub PauseDownstream()
            Dim i As Long
            For i = 1 To deferredCount
                paused(i) = laterPages(i).EnableCalculation
                If paused(i) Then laterPages(i).EnableCalculation = False
            Next i
        End Sub

        Private Sub ResumeDownstream(ByVal refresh As Boolean)
            Dim i As Long, restored As Boolean
            For i = 1 To deferredCount
                If paused(i) Then
                    laterPages(i).EnableCalculation = True
                    paused(i) = False
                    restored = True
                End If
            Next i
            ' Manual mode: only one dependency-ordered recalculation after all pages are live.
            If refresh And restored Then Application.Calculate
        End Sub

        Private Function ActiveRing() As Object
            Dim page As Object, hit As Object, i As Long, priority As Long, best As Long
            For Each page In ThisWorkbook.Worksheets
                Set hit = page.CircularReference
                If Not hit Is Nothing Then
                    monitor.TraceProbe "CircularReference=" & hit.Address(External:=True) & " Visible=" & page.Visible & " EnableCalculation=" & page.EnableCalculation
                    If page.EnableCalculation Then
                        priority = 1
                        If page.Name <> "__TurboShadow" Then
                            priority = 2
                            For i = 1 To n
                                If driver(i).Parent.Name = page.Name Then priority = 3: Exit For
                            Next i
                        End If
                        If priority > best Then
                            Set ActiveRing = hit
                            best = priority
                        End If
                    End If
                End If
            Next page
        End Function

        Private Sub TearRuntime(ByVal hit As Object)
            Dim label As Object, names As String, original As String, moved As String, smooth As String
            Dim previous As Object, cached As Variant, i As Long
            If n >= capacity Then Err.Raise 5, , "Tear set exceeds " & capacity
            If hit.Parent.Name = "__TurboShadow" Then Err.Raise 5, , "Shadow is circular"
            If Not hit.HasFormula Or hit.HasArray Or hit.MergeCells Then Err.Raise 5, , "Unsupported driver " & hit.Address(External:=True)
            If Not hit.ListObject Is Nothing Then Err.Raise 5, , "Table formula"
            cached = hit.Value2
            If VarType(cached) <> vbDouble Then Err.Raise 5, , "Non-numeric driver " & hit.Address(External:=True)
            For Each label In hit.Parent.Names
                names = names & Mid$(label.Name, InStrRev(label.Name, "!") + 1) & vbLf
            Next label
            n = n + 1
            Set driver(n) = hit
            templateX(n) = monitor.TemplateValue(hit.Parent.Name, hit.Row, hit.Column, CDbl(cached))
            If Val(Application.Version) >= 16 Then
                On Error GoTo LegacyFormula
                If hit.HasSpill Then GoTo SpillFormula
                original = hit.Formula2
                modern(n) = True
                On Error GoTo 0
            Else
                original = hit.Formula
            End If
        Translate:
            On Error GoTo 0
            moved = monitor.Qualify(original, hit.Parent.Name, names)
            smooth = monitor.Smooth(moved)
            If shadow Is Nothing Then
                Set previous = ThisWorkbook.ActiveSheet
                Set shadow = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
                shadow.Name = "__TurboShadow"
                previous.Activate
                shadow.Visible = xlSheetVeryHidden
            End If
            shadow.Cells(n, 4).NumberFormat = "@"
            shadow.Cells(n, 4).Value2 = original
            If shadow.Cells(n, 4).HasFormula Or shadow.Cells(n, 4).Value2 <> original Then Err.Raise 5, , "Formula backup mismatch"
            hit.Value2 = cached
            If modern(n) Then
                shadow.Cells(n, 1).Formula2 = moved
                If Len(smooth) > 0 Then shadow.Cells(n, 2).Formula2 = smooth
            Else
                shadow.Cells(n, 1).Formula = moved
                If Len(smooth) > 0 Then shadow.Cells(n, 2).Formula = smooth
            End If
            smoothFlag(n) = Len(smooth) > 0
            smoothing = smoothing Or smoothFlag(n)
            shadow.Cells(n, 3).Value2 = Abs(CInt(smoothFlag(n)))
            monitor.TraceProbe hit.Address(External:=True) & " -> __TurboShadow!A" & n & " " & Left$(original, 120)
            Exit Sub
        LegacyFormula:
            If Err.Number <> 438 Then Err.Raise Err.Number, , Err.Description
            monitor.TraceProbe "Formula2 unavailable: " & Err.Description
            original = hit.Formula
            Resume Translate
        SpillFormula:
            On Error GoTo 0
            Err.Raise 5, , "Spill formula"
        End Sub

        Private Sub ProbeAfterInputs()
            Dim hit As Object
            Application.Calculate
            Do
                Set hit = ActiveRing()
                If hit Is Nothing Then Exit Do
                TearRuntime hit
                Application.CalculateFull
            Loop
            If totalCalls = 1 Or n > 0 Then monitor.TraceProbe "CircularReference=null, 循环锚点数量=" & n
        End Sub

        Private Function SceneNumber() As Long
            SceneNumber = CLng(totalCalls)
        End Function

        {{bind}}
        Private Sub BindCells()
            Set shadow = ThisWorkbook.Worksheets("__TurboShadow")
        {{batches}}
            Dim i As Long
            smoothing = False
            For i = 1 To n
                ' TurboInit runs before the first input change. Never overwrite these seeds with later scenes.
                templateX(i) = driver(i).Value2
                smoothFlag(i) = (shadow.Cells(i, 3).Value2 = 1)
                If smoothFlag(i) Then smoothing = True
            Next i
        End Sub

        ' Group real coordinates independently of discovery order. Shadow rows stay stable.
        Private Sub IndexBlocks()
            Dim i As Long, j As Long, used(1 To capacity) As Boolean, k As Long
            Dim rowNo(1 To capacity) As Long, colNo(1 To capacity) As Long, tabNo(1 To capacity) As Long
            Erase writeSpan
            Erase spanLength
            Erase nextIndex
            synchronized = False
            For i = 1 To n
                rowNo(i) = driver(i).Row
                colNo(i) = driver(i).Column
                tabNo(i) = driver(i).Parent.Index
            Next i
            blockCount = 0
            For k = 1 To n
                If Not used(k) Then
                    i = k
                    Do
                        For j = 1 To n
                            If Not used(j) And tabNo(j) = tabNo(i) And colNo(j) = colNo(i) And rowNo(j) = rowNo(i) - 1 Then Exit For
                        Next j
                        If j > n Then Exit Do
                        i = j
                    Loop
                    blockCount = blockCount + 1
                    firstIndex(blockCount) = i
                    Do
                        used(i) = True
                        nextIndex(i) = 0
                        For j = 1 To n
                            If Not used(j) And tabNo(j) = tabNo(i) And colNo(j) = colNo(i) And rowNo(j) = rowNo(i) + 1 Then Exit For
                        Next j
                        If j > n Then Exit Do
                        nextIndex(i) = j
                        i = j
                    Loop
                    Set blocks(blockCount) = driver(k).Parent.Range(driver(firstIndex(blockCount)), driver(i))
                    blockSize(blockCount) = blocks(blockCount).Rows.Count
                    blockWidth(blockCount) = 1
                End If
            Next k
            ' Join equal vertical spans into rectangles, preserving column-major index order.
            Dim leftBlock As Long, rightBlock As Long, a As Long, b As Long, tail As Long
            For leftBlock = 1 To blockCount
                If blockWidth(leftBlock) > 0 Then
                    a = firstIndex(leftBlock)
                    tail = a
                    Do
                        For rightBlock = 1 To blockCount
                            b = firstIndex(rightBlock)
                            If blockWidth(rightBlock) > 0 And blockSize(leftBlock) = blockSize(rightBlock) Then
                                If tabNo(a) = tabNo(b) And rowNo(a) = rowNo(b) And colNo(b) = colNo(a) + blockWidth(leftBlock) Then Exit For
                            End If
                        Next rightBlock
                        If rightBlock > blockCount Then Exit Do
                        Do While nextIndex(tail) <> 0
                            tail = nextIndex(tail)
                        Loop
                        nextIndex(tail) = b
                        blockWidth(leftBlock) = blockWidth(leftBlock) + blockWidth(rightBlock)
                        blockWidth(rightBlock) = 0
                        Set blocks(leftBlock) = driver(a).Resize(blockSize(leftBlock), blockWidth(leftBlock))
                    Loop
                End If
            Next leftBlock
            Set truthRange = shadow.Range("A1:A" & n)
            Set smoothRange = shadow.Range("B1:B" & n)
        End Sub

        ' Skip unchanged coordinates and coalesce the remaining vertical runs.
        ' Keep x identical to the actual sheet, including sub-threshold deltas.
        Private Sub WriteChanges(ByVal b As Long, ByRef x() As Double)
            Dim changed(1 To capacity) As Boolean, ids(1 To capacity) As Long
            Dim i As Long, k As Long, count As Long, dirtyCount As Long
            Dim height As Long, width As Long, first As Long, last As Long, j As Long
            Dim v As Variant, startId As Long, runLength As Long
            height = blockSize(b)
            width = blockWidth(b)
            count = height * width
            i = firstIndex(b)
            For k = 1 To count
                ids(k) = i
                If Abs(x(i) - onSheet(i)) <= 1E-15 Then
                    x(i) = onSheet(i)
                Else
                    dirtyCount = dirtyCount + 1
                    changed(k) = True
                End If
                i = nextIndex(i)
            Next k
            avoidedWrites = avoidedWrites + count - dirtyCount
            If dirtyCount = 0 Then Exit Sub
            If count = 1 Then
                driver(ids(1)).Value2 = x(ids(1))
            ElseIf dirtyCount = count Then
                ReDim v(1 To height, 1 To width)
                For k = 1 To count
                    v(1 + ((k - 1) Mod height), 1 + (k - 1) \ height) = x(ids(k))
                Next k
                blocks(b).Value2 = v
            Else
                k = 1
                Do While k <= count
                    If changed(k) Then
                        first = k
                        Do While k Mod height <> 0
                            If Not changed(k + 1) Then Exit Do
                            k = k + 1
                        Loop
                        last = k
                        startId = ids(first)
                        runLength = last - first + 1
                        If runLength = 1 Then
                            driver(startId).Value2 = x(startId)
                        Else
                            If spanLength(startId) <> runLength Then
                                Set writeSpan(startId) = driver(startId).Resize(runLength, 1)
                                spanLength(startId) = runLength
                            End If
                            ReDim v(1 To runLength, 1 To 1)
                            For j = first To last
                                v(j - first + 1, 1) = x(ids(j))
                            Next j
                            writeSpan(startId).Value2 = v
                        End If
                    End If
                    k = k + 1
                Loop
            End If
            For k = 1 To count
                onSheet(ids(k)) = x(ids(k))
            Next k
        End Sub

        Private Sub Transfer(ByRef x() As Double, ByVal writing As Boolean, Optional ByVal nativeRead As Boolean = False, Optional ByVal sparse As Boolean = False)
            Dim b As Long, i As Long, j As Long, col As Long, v As Variant, cellValue As Variant, flag As Variant
            If nativeRead Then synchronized = False
            For b = 1 To blockCount
                If blockWidth(b) = 0 Then GoTo NextBlock
                i = firstIndex(b)
                If Not nativeRead Then
                    flag = blocks(b).HasFormula
                    If IsNull(flag) Or flag Then Err.Raise 5, , "Driver formula changed"
                End If
                If writing Then
                    If sparse And synchronized Then
                        WriteChanges b, x
                        GoTo NextBlock
                    End If
                    ReDim v(1 To blockSize(b), 1 To blockWidth(b))
                Else
                    v = blocks(b).Value2
                End If
                For col = 1 To blockWidth(b)
                    For j = 1 To blockSize(b)
                        If writing Then
                            v(j, col) = x(i)
                        Else
                            If IsArray(v) Then cellValue = v(j, col) Else cellValue = v
                            If VarType(cellValue) <> vbDouble Then Err.Raise 5, , "Non-numeric driver"
                            x(i) = cellValue
                        End If
                        onSheet(i) = x(i)
                        i = nextIndex(i)
                    Next j
                Next col
                If writing Then blocks(b).Value2 = v
        NextBlock:
            Next b
            synchronized = Not nativeRead
        End Sub

        Private Sub Recalculate(ByRef x() As Double)
            Dim t0 As Currency, t1 As Currency, t2 As Currency
            steps = steps + 1
            Pulse False
            If confirmedMap Then
                confirmedMap = False
                Exit Sub
            End If
            ReadCounter t0
            Transfer x, True, False, True
            ReadCounter t1
            Application.Calculate
            ReadCounter t2
            timedRounds = timedRounds + 1
            writeTicks = writeTicks + t1 - t0
            calcTicks = calcTicks + t2 - t1
        End Sub

        Private Sub ReadMap(ByRef dest() As Double, ByVal useSmooth As Boolean)
            Dim i As Long, v As Variant, a As Variant, b As Variant
            a = truthRange.Value2
            If useSmooth Then b = smoothRange.Value2
            For i = 1 To n
                If useSmooth And smoothFlag(i) Then
                    If n = 1 Then v = b Else v = b(i, 1)
                Else
                    If n = 1 Then v = a Else v = a(i, 1)
                End If
                If VarType(v) <> vbDouble Then Err.Raise 5, , "Invalid map value at shadow row " & i
                dest(i) = v
            Next i
        End Sub

        Private Function TrueResidual() As Double
            Dim x(1 To capacity) As Double, g(1 To capacity) As Double, ratio As Double, flag As Variant
            flag = truthRange.HasFormula
            If IsNull(flag) Or Not flag Then Err.Raise 5, , "Missing shadow formula"
            Transfer x, False
            ReadMap g, False
            TrueResidual = CheckPoint(x, g, ratio)
        End Function

        Private Function UnsafeSeed(ByRef x() As Double) As Boolean
            Dim i As Long, magnitude As Double
            For i = 1 To n
                magnitude = Abs(templateX(i))
                If magnitude < 1# Then magnitude = 1#
                ' A negative value alone is legitimate. A sign reversal from a positive
                ' template is only a reason to choose a safer start, never to clamp data.
                If Abs(x(i)) / magnitude > 1E+8 Or (templateX(i) > 0# And x(i) < 0#) Then
                    UnsafeSeed = True
                    Exit Function
                End If
            Next i
        End Function

        Private Function MaxMagnitude(ByRef x() As Double) As Double
            Dim i As Long
            For i = 1 To n
                If Abs(x(i)) > MaxMagnitude Then MaxMagnitude = Abs(x(i))
            Next i
        End Function

        Private Function StartNative(ByRef seed() As Double, ByVal limit As Long) As Double
            Dim i As Long, original As String
            ' Rebuild downstream caches from fixed drivers before restoring the circular
            ' formulas. Reassigning Formula between batches would discard Excel's progress.
            Application.Iteration = False
            Transfer seed, True, True
            Application.Calculate
            StartNative = TrueResidual()
            Application.MaxIterations = limit
            Application.Iteration = True
            For i = 1 To n
                original = shadow.Cells(i, 4).Value2
                If modern(i) Then driver(i).Formula2 = original Else driver(i).Formula = original
            Next i
        End Function

        Private Sub TryNative()
            Dim i As Long, nativeX(1 To capacity) As Double
            Dim oldLimit As Long, oldChange As Double, note As String, measured As Double
            Dim budget As Long, batch As Long, growing As Long
            Dim previousRaw As Double, previousNorm As Double, magnitude As Double
            Dim mapped(1 To capacity) As Double, ratio As Double, candidate(1 To capacity) As Double, candidateRatio As Double
            oldLimit = Application.MaxIterations
            oldChange = Application.MaxChange
            nativeUsed = True
            nativeCount = nativeCount + 1
            divergence = ""
            On Error GoTo NativeFailed
            Application.MaxChange = tolerance
            Transfer nativeX, False
            If bestRaw > 100# Or lastRaw > 100# Or UnsafeSeed(nativeX) Or UnsafeSeed(bestX) Then
                monitor.TraceProbe "Native reset scene=" & totalCalls & ", residual=" & lastRaw
                previousNorm = MaxMagnitude(templateX)
                previousRaw = StartNative(templateX, nativeBatch)
            Else
                previousNorm = MaxMagnitude(bestX)
                previousRaw = StartNative(bestX, nativeBatch)
            End If
            If bestRatio <= 1# Then GoTo ReTear
            candidateRatio = bestRatio
            Do While budget < nativeBudget
                batch = nativeBatch
                If batch > nativeBudget - budget Then batch = nativeBudget - budget
                Application.MaxIterations = batch
                For i = 1 To blockCount
                    If blockWidth(i) > 0 Then blocks(i).Dirty
                Next i
                Pulse False
                Application.Calculate
                budget = budget + batch
                Transfer nativeX, False, True
                truthRange.Calculate
                ReadMap mapped, False
                magnitude = MaxMagnitude(nativeX)
                ' The iterative cache only nominates a candidate. Recheck it with
                ' all drivers fixed before replacing the best verified vector.
                measured = CheckPoint(nativeX, mapped, ratio, True)
                If ratio < candidateRatio Then
                    candidateRatio = ratio
                    For i = 1 To n
                        candidate(i) = nativeX(i)
                    Next i
                End If
                If withinTolerance Then Exit Do
                ' Comparing norms directly avoids division by zero for a zero seed.
                If magnitude > previousNorm And measured >= previousRaw Then
                    growing = growing + 1
                Else
                    growing = 0
                End If
                If growing >= 2 Then
                    divergence = "budget=" & budget & ", norm=" & previousNorm & " -> " & magnitude & _
                                 ", residual=" & previousRaw & " -> " & measured & ", replay MaxIterations=" & replayLimit
                    ' Discard all search candidates, including the earlier Anderson best.
                    ' If Excel rejects the replay, retain the clean template and report it.
                    For i = 1 To n
                        bestX(i) = templateX(i)
                    Next i
                    bestRaw = 1E+308
                    bestRatio = 1E+308
                    Application.MaxChange = replayChange
                    previousRaw = StartNative(templateX, replayLimit)
                    Pulse False
                    Application.Calculate
                    Transfer nativeX, False, True
                    For i = 1 To n
                        bestX(i) = nativeX(i)
                    Next i
                    bestRaw = 1E+308
                    bestRatio = 1E+308
                    GoTo ReTear
                End If
                previousRaw = measured
                previousNorm = magnitude
            Loop
            Application.Iteration = False
            If candidateRatio < bestRatio Then
                Transfer candidate, True, True
                Application.Calculate
                measured = TrueResidual()
            End If
        ReTear:
            On Error GoTo 0
            Application.Iteration = False
            Application.MaxIterations = oldLimit
            Application.MaxChange = oldChange
            Transfer bestX, True, True
            If Len(divergence) > 0 Then
                If Len(note) > 0 Then divergence = divergence & ", replay failed: " & note
                monitor.Diverged CLng(totalCalls), SceneNumber(), divergence
                Exit Sub
            End If
            If Len(note) > 0 Then
                monitor.TraceProbe "Native attempt failed: " & note
                Exit Sub
            End If
            monitor.TraceProbe "Native scene=" & totalCalls & ", budget=" & budget & ", best verified residual=" & bestRaw
            Exit Sub
        NativeFailed:
            note = Err.Description
            Resume ReTear
        End Sub

        ' Report absolute and relative maxima separately. They may occur at different
        ' anchors, so the convergence test must be normalized before taking the maximum.
        Private Function CheckPoint(ByRef x() As Double, ByRef g() As Double, ByRef ratio As Double, Optional ByVal proxy As Boolean = False) As Double
            Dim i As Long, r As Double, tol As Double, magnitude As Double, scaled As Double
            ratio = 0#
            maxRelative = 0#
            worstCell = 1
            For i = 1 To n
                r = Abs(g(i) - x(i))
                magnitude = Abs(x(i))
                If magnitude < 1# Then magnitude = 1#
                tol = tolerance + relativeTolerance * magnitude
                scaled = r / magnitude
                If scaled > maxRelative Then maxRelative = scaled
                If r > CheckPoint Then
                    CheckPoint = r
                    worstCell = i
                End If
                scaled = r / tol
                If scaled > ratio Then ratio = scaled
            Next i
            maxRatio = ratio
            withinTolerance = (maxRatio <= 1#)
            lastRaw = CheckPoint
            If steps = 1 Then initialRatio = ratio
            If Not proxy And (ratio < bestRatio Or (ratio = bestRatio And CheckPoint < bestRaw)) Then
                bestRaw = CheckPoint
                bestRatio = ratio
                For i = 1 To n
                    bestX(i) = x(i)
                    bestNext(i) = g(i)
                Next i
            End If
        End Function

        Private Function Measure(ByRef x() As Double, ByRef g() As Double, ByRef residual As Double) As Boolean
            Dim i As Long, raw As Double
            Recalculate x
            ReadMap g, smoothing
            If smoothing Then
                Dim actual(1 To capacity) As Double
                ReadMap actual, False
                raw = CheckPoint(x, actual, residual)
                If steps = 1 Then ReadMap seedNext, False
            ElseIf steps = 1 Then
                Dim k As Long
                For k = 1 To n
                    seedNext(k) = g(k)
                Next k
            End If
            raw = CheckPoint(x, g, residual, smoothing)
            If withinTolerance Then
                ' An intermediate Steffensen probe can be the actual accepted point.
                If smoothing Then
                    For i = 1 To n
                        xSmooth(i) = x(i)
                    Next i
                End If
                Measure = True
                Exit Function
            End If
            If steps = 1 Or residual < bestResidual * progressFactor Then
                staleSteps = 0
            Else
                staleSteps = staleSteps + 1
            End If
            If steps = 1 Or residual < bestResidual Then bestResidual = residual
            Measure = (staleSteps >= stallLimit Or steps >= stepLimit)
        End Function

        ' Solve (DF^T DF + lambda I) a = DF^T f by partial pivoting.
        Private Function LeastSquares(ByRef x() As Double, ByRef df() As Double, ByRef f() As Double, ByVal k As Long, ByRef a() As Double) As Boolean
            Dim h(1 To depth, 1 To depth + 1) As Double
            Dim maxDiag As Double, reg As Double, magnitude As Double, rhs As Double
            Dim scaled(1 To depth) As Double
            Dim i As Long, j As Long, u As Long, p As Long, z As Double
            For u = 1 To n
                magnitude = Abs(x(u))
                If magnitude < 1# Then magnitude = 1#
                rhs = f(u) / magnitude
                For i = 1 To k
                    scaled(i) = df(u, i) / magnitude
                Next i
                For i = 1 To k
                    For j = 1 To k
                        h(i, j) = h(i, j) + scaled(i) * scaled(j)
                    Next j
                    h(i, k + 1) = h(i, k + 1) + scaled(i) * rhs
                Next i
            Next u
            For i = 1 To k
                If h(i, i) > maxDiag Then maxDiag = h(i, i)
            Next i
            reg = 1E-15 * maxDiag + 1E-30
            For i = 1 To k
                h(i, i) = h(i, i) + reg
            Next i
            For i = 1 To k
                p = i
                For j = i + 1 To k
                    If Abs(h(j, i)) > Abs(h(p, i)) Then p = j
                Next j
                If Abs(h(p, i)) <= 1E-300 Then Exit Function
                For u = i To k + 1
                    z = h(i, u)
                    h(i, u) = h(p, u)
                    h(p, u) = z
                Next u
                For j = i + 1 To k
                    z = h(j, i) / h(i, i)
                    For u = i To k + 1
                        h(j, u) = h(j, u) - z * h(i, u)
                    Next u
                Next j
            Next i
            For i = k To 1 Step -1
                z = h(i, k + 1)
                For j = i + 1 To k
                    z = z - h(i, j) * a(j)
                Next j
                a(i) = z / h(i, i)
            Next i
            LeastSquares = True
        End Function

        Private Sub Solve(ByRef x() As Double)
            Dim g(1 To capacity) As Double, f(1 To capacity) As Double, candidate(1 To capacity) As Double
            Dim trialG(1 To capacity) As Double, second(1 To capacity) As Double
            Dim oldG(1 To capacity) As Double, oldF(1 To capacity) As Double
            Dim df(1 To capacity, 1 To depth) As Double, dg(1 To capacity, 1 To depth) As Double
            Dim a(1 To depth) As Double, norm As Double, trial As Double
            Dim denom As Double, jump As Double, bound As Double
            Dim i As Long, j As Long, k As Long, plain As Long
            Dim history As Boolean, extrapolate As Boolean
            If Measure(x, g, norm) Then Exit Sub
            Do
                extrapolate = False
                For i = 1 To n
                    f(i) = g(i) - x(i)
                    candidate(i) = g(i)
                Next i
                If plain > 0 Then
                    plain = plain - 1
                ElseIf n = 1 Then
                    ' Steffensen using x, g(x), g(g(x)).
                    If Measure(g, second, trial) Then Exit Sub
                    denom = (second(1) - g(1)) - f(1)
                    If Abs(denom) > 1E-28 Then
                        jump = -f(1) * f(1) / denom
                        bound = 1000# * Abs(f(1))
                        If Abs(jump) > bound Then jump = Sgn(jump) * bound
                        candidate(1) = x(1) + jump
                        extrapolate = True
                    Else
                        x(1) = g(1)
                        g(1) = second(1)
                        norm = trial
                        GoTo ContinueLoop
                    End If
                Else
                    ' Type II Anderson, retaining the last min(5,n) secants.
                    If history Then
                        If k = depth Or k = n Then
                            For j = 2 To k
                                For i = 1 To n
                                    df(i, j - 1) = df(i, j)
                                    dg(i, j - 1) = dg(i, j)
                                Next i
                            Next j
                            k = k - 1
                        End If
                        k = k + 1
                        For i = 1 To n
                            df(i, k) = f(i) - oldF(i)
                            dg(i, k) = g(i) - oldG(i)
                        Next i
                        If LeastSquares(x, df, f, k, a) Then
                            For i = 1 To n
                                For j = 1 To k
                                    candidate(i) = candidate(i) - dg(i, j) * a(j)
                                Next j
                            Next i
                            extrapolate = True
                        End If
                    End If
                    For i = 1 To n
                        oldF(i) = f(i)
                        oldG(i) = g(i)
                    Next i
                    history = True
                End If
                If Measure(candidate, trialG, trial) Then Exit Sub
                If extrapolate And trial > norm Then
                    ' Retain the last accepted x and g. Discard all contaminated secants.
                    k = 0
                    history = False
                    plain = 2
                Else
                    For i = 1 To n
                        x(i) = candidate(i)
                        g(i) = trialG(i)
                    Next i
                    norm = trial
                End If
        ContinueLoop:
            Loop
        End Sub

        ' The orbit begins at the snapped state or at the original seed. No accelerated trials enter history.
        Private Function FindOrbit(ByRef seed() As Double, ByVal snapped As Boolean) As Long
            Dim orbitHist(0 To orbitLimit, 1 To capacity) As Double, orbitRes(0 To orbitLimit) As Double
            Dim x(1 To capacity) As Double, g(1 To capacity) As Double, distance(0 To orbitLimit) As Double
            Dim i As Long, j As Long, t As Long, p As Long, chosen As Long, phase As Long
            Dim ratio As Double, magnitude As Double, delta As Double, same As Boolean, changed As Boolean
            If snapped Then
                ReadMap x, False
                Recalculate x
                ReadMap g, False
            Else
                For i = 1 To n
                    x(i) = seed(i)
                    g(i) = seedNext(i)
                Next i
            End If
            For t = 0 To orbitLimit
                If t > 0 Then
                    If steps >= stepLimit Then Exit Function
                    For i = 1 To n
                        x(i) = g(i)
                    Next i
                    Recalculate x
                    ReadMap g, False
                End If
                orbitRes(t) = CheckPoint(x, g, ratio)
                If withinTolerance Then
                    If t = 0 And Not snapped Then Recalculate x
                    Exit Function
                End If
                For i = 1 To n
                    orbitHist(t, i) = x(i)
                    If snapped Then
                        delta = x(i) - xSmooth(i)
                        distance(t) = distance(t) + delta * delta
                    End If
                Next i
                For p = 1 To maxPeriod
                    If p > t Then Exit For
                    same = True
                    For i = 1 To n
                        magnitude = Abs(x(i))
                        If magnitude < 1# Then magnitude = 1#
                        If Abs(x(i) - orbitHist(t - p, i)) > 1E-13 * magnitude Then
                            same = False
                            Exit For
                        End If
                    Next i
                    If same Then
                        phase = ((nativeLimit - t) Mod p + p) Mod p
                        chosen = t
                        If phase > 0 Then chosen = t - p + phase
                        For j = t - p + 1 To t
                            If orbitRes(j) < orbitRes(chosen) Then
                                chosen = j
                            ElseIf snapped And orbitRes(j) = orbitRes(chosen) Then
                                If distance(j) < distance(chosen) Then chosen = j
                            End If
                        Next j
                        For i = 1 To n
                            If x(i) <> orbitHist(chosen, i) Then changed = True
                            x(i) = orbitHist(chosen, i)
                        Next i
                        If changed Then
                            If steps >= stepLimit Then Exit Function
                            Recalculate x
                            ReadMap g, False
                            orbitRes(chosen) = CheckPoint(x, g, ratio)
                        End If
                        If orbitRes(chosen) > worstOrbitResidual Then worstOrbitResidual = orbitRes(chosen)
                        FindOrbit = p
                        Exit Function
                    End If
                Next p
            Next t
        End Function

        ' A failed orbit test may have left the sheet far from its best point.
        ' Restart with fresh secants only if the map has actually made progress.
        Private Sub RestartSolve(ByRef x() As Double)
            Dim i As Long, j As Long, g(1 To capacity) As Double, ratio As Double, raw As Double
            monitor.TraceProbe "Restart: steps=" & steps & ", best residual=" & bestRaw
            For i = 1 To n
                x(i) = bestNext(i)
            Next i
            For j = 1 To 3
                If steps >= stepLimit Then Exit Sub
                Recalculate x
                ReadMap g, False
                raw = CheckPoint(x, g, ratio)
                If withinTolerance Then Exit Sub
                For i = 1 To n
                    x(i) = (x(i) + g(i)) / 2#
                Next i
            Next j
            If steps >= stepLimit Then Exit Sub
            staleSteps = 0
            bestResidual = 1E+300
            Solve x
        End Sub

        Public Sub TurboCalculate()
            Dim mode As Long, i As Long, events As Boolean, note As String
            Dim x(1 To capacity) As Double, seed(1 To capacity) As Double
            Dim snapped As Boolean, period As Long, finalError As Double, retried As Boolean
            If monitor Is Nothing Then Exit Sub
            mode = Application.Calculation
            events = Application.EnableEvents
            totalCalls = totalCalls + 1
            bestRaw = 1E+308
            nativeUsed = False
            steps = 0
            staleSteps = 0
            bestResidual = 0#
            bestRatio = 1E+308
            initialRatio = 0#
            withinTolerance = False
            On Error GoTo Failed
            Application.Calculation = xlCalculationManual
            Application.Iteration = False
            If n = 0 Or totalCalls = 1 Then
                Application.EnableEvents = False
                ProbeAfterInputs
                Application.EnableEvents = events
                If n = 0 Then
                    noCycle = noCycle + 1
                    monitor.ResidualMetrics CLng(totalCalls), 0#, 0#
                    monitor.Capture CLng(totalCalls), SceneNumber(), -1#, "", 0, 0, False
                    Application.Calculation = mode
                    StepCompleted 0
                    Exit Sub
                End If
            End If
            If totalCalls = 1 Or blockCount = 0 Then IndexBlocks
            For i = 1 To blockCount
                If Not blocks(i).Parent.EnableCalculation Then
                    note = "Disabled driver: " & blocks(i).Address(External:=True)
                    GoTo ReportFailure
                End If
            Next i
            PauseDownstream
            confirmedMap = False
            Dim tStart As Currency, tEnd As Currency
            If needCold Or Len(divergence) > 0 Then
                Transfer templateX, True
                Application.CalculateFull
                ' A fresh seed for a new call is not an additional retry.
                divergence = ""
                Transfer x, False
            Else
                Transfer x, False
                ' Manual calculation can leave a stale shadow after the macro changes inputs.
                ' Confirm once, without writing. Reuse the fresh map as the first measurement.
                ReadCounter tStart
                Application.Calculate
                ReadCounter tEnd
                calcTicks = calcTicks + tEnd - tStart
                timedRounds = timedRounds + 1
                finalError = TrueResidual()
                If withinTolerance Then GoTo PublishPoint
                If canonicalSeed And (finalError > 100# Or UnsafeSeed(x)) Then
                    ' Discontinuous input / unsafe scale: start independent shards identically.
                    For i = 1 To n
                        x(i) = templateX(i)
                    Next i
                    bestRatio = 1E+308
                    bestRaw = 1E+308
                Else
                    confirmedMap = True
                End If
            End If
        BeginAttempt:
            For i = 1 To n
                seed(i) = x(i)
            Next i
            Solve x
            snapped = smoothing And withinTolerance
            If snapped Or Not withinTolerance Then
                withinTolerance = False
                If steps < stepLimit Then period = FindOrbit(seed, snapped)
            End If
            If Not withinTolerance And period = 0 And Not smoothing And bestRatio < initialRatio * 0.5 And steps < stepLimit Then
                RestartSolve x
            End If
            If withinTolerance And period = 0 Then finalError = TrueResidual()
            If (Not withinTolerance Or period > 0) And Not retried Then
                ' No secants, best vectors, period history or counters may leak into
                ' the retry. The initial snapshot is taken in TurboInit, before Run.
                retried = True
                coldRestarts = coldRestarts + 1
                If UnsafeSeed(seed) Then monitor.TraceProbe "Native reset avoided: unsafe input, restarting from template"
                Transfer templateX, True
                For i = 1 To n
                    x(i) = templateX(i)
                Next i
                period = 0
                snapped = False
                steps = 0
                staleSteps = 0
                bestRaw = 1E+308
                bestRatio = 1E+308
                initialRatio = 0#
                bestResidual = 0#
                withinTolerance = False
                GoTo BeginAttempt
            End If
            If Not withinTolerance Or period > 0 Then
                If bestRatio > 1# And bestRaw > 0.000001 Then TryNative
                Transfer bestX, True
                Application.Calculate
            End If
        PublishPoint:
            ResumeDownstream True
            If Not ActiveRing() Is Nothing Then
                note = "Unresolved circular reference"
                GoTo ReportFailure
            End If
            finalError = TrueResidual()
            Application.Calculation = mode
            If period > 0 Then
                orbitCaughtCount = orbitCaughtCount + 1
                If period > peakPeriod Then peakPeriod = period
                If steps > peakOrbitSteps Then peakOrbitSteps = steps
                If finalError > worstOrbitResidual Then worstOrbitResidual = finalError
            End If
            needCold = retried Or nativeUsed Or period > 0 Or Not withinTolerance Or Len(divergence) > 0 Or staleSteps >= stallLimit
            monitor.ResidualMetrics CLng(totalCalls), maxRelative, maxRatio
            monitor.Capture CLng(totalCalls), SceneNumber(), finalError, driver(worstCell).Address(External:=True), steps, period, nativeUsed
            If Not withinTolerance Or Len(divergence) > 0 Then
                StepCompleted 0
            Else
                If finalError > MaxFinalResidual Then MaxFinalResidual = finalError
                converged = converged + 1
                successSteps = successSteps + steps
                If steps > peakSteps Then peakSteps = steps
                StepCompleted steps
            End If
            Exit Sub
        Failed:
            note = "error " & Err.Number & ": " & Err.Description
        ReportFailure:
            needCold = True
            monitor.Fail "Scene=" & totalCalls & ", tears=" & n & ", steps=" & steps & ", " & note
            On Error Resume Next
            ResumeDownstream False
            Application.EnableEvents = events
            Application.Calculation = mode
        End Sub
        """.ReplaceLineEndings("\r\n");
    }
}
