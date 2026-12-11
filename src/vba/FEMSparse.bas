Option Explicit
' Optional Eigen sparse LDLT for an assembled symmetric band operator.
' Force/material evaluation, nonlinear convergence and fallback remain in VBA.
#If Win64 Then
Private Declare PtrSafe Function LoadLibraryExW Lib "kernel32" (ByVal path As LongPtr, ByVal file As LongPtr, ByVal flags As Long) As LongPtr
Private Declare PtrSafe Function GetModuleHandleW Lib "kernel32" (ByVal name As LongPtr) As LongPtr
Private Declare PtrSafe Function GetModuleFileNameW Lib "kernel32" (ByVal module As LongPtr, ByVal buffer As LongPtr, ByVal size As Long) As Long
Private Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal module As LongPtr, ByVal name As String) As LongPtr
Private Declare PtrSafe Function SparseAbi Lib "soilfem_sparse_x64.dll" Alias "sfs_abi" () As Long
Private Declare PtrSafe Function SparseNextSessionKey Lib "soilfem_sparse_x64.dll" Alias "sfs_next_session_key" () As LongLong
Private Declare PtrSafe Function SparseFactor Lib "soilfem_sparse_x64.dll" Alias "sfs_factor_band" (ByVal n As Long, ByVal bw As Long, ByVal ld As Long, ByVal band As LongPtr, ByVal locked As LongPtr, ByVal limitBytes As Double, ByRef token As LongLong, ByVal metrics As LongPtr) As Long
Private Declare PtrSafe Function SparseFactorMapped Lib "soilfem_sparse_x64.dll" Alias "sfs_factor_band_mapped" (ByVal n As Long, ByVal bw As Long, ByVal ld As Long, ByVal band As LongPtr, ByVal locked As LongPtr, ByVal nScatter As Long, ByVal scRow As LongPtr, ByVal scCol As LongPtr, ByVal patternKey As LongLong, ByVal limitBytes As Double, ByRef token As LongLong, ByVal metrics As LongPtr) As Long
Private Declare PtrSafe Function SparseFactorElementsSPD Lib "soilfem_sparse_x64.dll" Alias "sfs_factor_elements_spd" (ByVal n As Long, ByVal ne As Long, ByVal mLocal As Long, ByVal blocks As LongPtr, ByVal mapping As LongPtr, ByVal activeMask As LongPtr, ByVal locked As LongPtr, ByVal limitBytes As Double, ByRef token As LongLong, ByVal metrics As LongPtr) As Long
Private Declare PtrSafe Function SparseSolve Lib "soilfem_sparse_x64.dll" Alias "sfs_solve" (ByVal token As LongLong, ByVal n As Long, ByVal rhs As LongPtr, ByVal prescribed As LongPtr, ByVal tolerance As Double, ByVal result As LongPtr, ByVal metrics As LongPtr) As Long
Private Declare PtrSafe Function SparseRelease Lib "soilfem_sparse_x64.dll" Alias "sfs_release" (ByVal token As LongLong) As Long
Private Declare PtrSafe Function SparseLUSolve Lib "soilfem_sparse_x64.dll" Alias "sfslu_solve_csr" (ByVal n As Long, ByVal nnz As Long, ByVal rows As LongPtr, ByVal columns As LongPtr, ByVal values As LongPtr, ByVal rhs As LongPtr, ByVal tolerance As Double, ByVal limitBytes As Double, ByVal result As LongPtr, ByVal metrics As LongPtr) As Long
Private Declare PtrSafe Function SparseLUBudget Lib "soilfem_sparse_x64.dll" Alias "sfslu_budget_diagnostics" (ByVal metrics As LongPtr) As Long
Private Declare PtrSafe Function SparseLMBudget Lib "soilfem_sparse_x64.dll" Alias "sfslm_budget_diagnostics" (ByVal metrics As LongPtr) As Long
Private Declare PtrSafe Function SparseRegularized Lib "soilfem_sparse_x64.dll" Alias "sfslu_regularized_csr" (ByVal n As Long, ByVal nnz As Long, ByVal rows As LongPtr, ByVal columns As LongPtr, ByVal values As LongPtr, ByVal locked As LongPtr, ByVal rhs As LongPtr, ByVal damping As Double, ByVal tolerance As Double, ByVal limitBytes As Double, ByVal result As LongPtr, ByVal metrics As LongPtr) As Long
Private mHandle As LongPtr, mToken As LongLong
Private mMappedSeq As LongLong
Private mFlowToken As LongLong
#End If
Private mChecked As Boolean, mAvailable As Boolean, mUsed As Boolean, mStarted As Boolean
Private mHasMappedApi As Boolean, mHasElementsApi As Boolean, mHasSessionKeyApi As Boolean
Private mMappedLastValid As Boolean, mMappedLastGen As Long, mMappedLastDof As Long, mMappedLastBand As Long, mMappedLastN As Long, mMappedLastRcm As Boolean
Private mFlowCacheActive As Boolean, mFlowN As Long, mFlowNe As Long, mFlowMLocal As Long
Private mFactorGeneration As Long, mConstraintGeneration As Long, mRejectedGeneration As Long
Private mMetrics(0 To 7) As Double
Public FEMSparseFactorCalls As Long, FEMSparseSolveCalls As Long, FEMSparseFlowSolveCalls As Long
Public FEMSparseReason As String
Public FEMSparseLMCalls As Long

Public Sub FEMSparseReset()
  FEMSparseReleaseFactor
  FEMSparseEndFlowCache
  mChecked = False: mAvailable = False: mStarted = True: mRejectedGeneration = -1
  mHasMappedApi = False: mHasElementsApi = False: mHasSessionKeyApi = False: mMappedLastValid = False
  FEMSparseLMCalls = 0: FEMSparseFactorCalls = 0: FEMSparseSolveCalls = 0: FEMSparseFlowSolveCalls = 0: FEMSparseReason = "NOT_SELECTED"
End Sub

Public Sub FEMSparseBeginFlowCache()
  FEMSparseEndFlowCache
  mFlowCacheActive = True
End Sub

Public Sub FEMSparseEndFlowCache()
#If Win64 Then
  On Error Resume Next
  If mFlowToken <> 0 Then SparseRelease mFlowToken
  mFlowToken = 0
  On Error GoTo 0
#End If
  mFlowCacheActive = False: mFlowN = 0: mFlowNe = 0: mFlowMLocal = 0
End Sub

Public Sub FEMSparseReleaseFactor()
#If Win64 Then
  On Error Resume Next
  If mToken <> 0 Then SparseRelease mToken
  mToken = 0
  On Error GoTo 0
#End If
  mUsed = False
End Sub

Public Function FEMSparseHasFactor() As Boolean
  FEMSparseHasFactor = mUsed
End Function

' True when FEMSparseTryBandSolve is expected to handle the next symmetric band
' solve directly from OriginalMat, so SetBoundaryCondition can skip the dense
' OriginalMat -> P6FactoredBand copy (falling back lazily if sparse rejects).
Public Function FEMSparseWillHandleBand() As Boolean
#If Win64 Then
  If P6ReadSetting("NATIVE_SPARSE_DIRECT", 0#) <> 1# Then Exit Function
  If P6UseCSR Or P6NeedsFullNonsymmetric() Or P3HasJointElements Or FSActive Or P6MixedUP Or P6ConsolActive Then Exit Function
  If Not mStarted Then FEMSparseReset
  If Not SparseAvailable() Then Exit Function
  If mRejectedGeneration = P6TangentGeneration Then Exit Function
  If nDof < 1 Or lastDof <> nDof - 1 Or BandWidth < 0 Then Exit Function
  FEMSparseWillHandleBand = True
#End If
End Function

Private Function SparseAvailable() As Boolean
#If Win64 Then
  Dim path As String, dllName As String, loaded As String, size As Long, entry As Variant
  If FEMNativeModeText() <> "AUTO" And FEMNativeModeText() <> "BAND" Then FEMSparseReason = "NATIVE_OFF": Exit Function
  If mChecked Then SparseAvailable = mAvailable: Exit Function
  mChecked = True
  On Error GoTo Failed
  dllName = "soilfem_sparse_x64.dll": path = ThisWorkbook.path & Application.PathSeparator & dllName
  If Len(Dir$(path)) = 0 Then FEMSparseReason = "DLL_NOT_FOUND": Exit Function
  If mHandle = 0 Then mHandle = GetModuleHandleW(StrPtr(dllName))
  If mHandle <> 0 Then
    loaded = String$(32768, vbNullChar): size = GetModuleFileNameW(mHandle, StrPtr(loaded), Len(loaded))
    If size = 0 Or size >= Len(loaded) Then FEMSparseReason = "DLL_PATH_UNVERIFIED": Exit Function
    If StrComp(Left$(loaded, size), path, vbTextCompare) <> 0 Then FEMSparseReason = "DLL_LOADED_OTHER_PATH": Exit Function
  Else
    mHandle = LoadLibraryExW(StrPtr(path), 0, &H1100)
  End If
  If mHandle = 0 Then FEMSparseReason = "DLL_LOAD_FAILED": Exit Function
  For Each entry In Array("sfs_abi", "sfs_factor_band", "sfs_solve", "sfs_release")
    If GetProcAddress(mHandle, CStr(entry)) = 0 Then FEMSparseReason = "DLL_ENTRY_MISSING": Exit Function
  Next entry
  If SparseAbi() <> &H10000 Then FEMSparseReason = "DLL_ABI_MISMATCH": Exit Function
  mHasMappedApi = (GetProcAddress(mHandle, "sfs_factor_band_mapped") <> 0)
  mHasElementsApi = (GetProcAddress(mHandle, "sfs_factor_elements_spd") <> 0)
  mHasSessionKeyApi = (GetProcAddress(mHandle, "sfs_next_session_key") <> 0)
  mAvailable = True: FEMSparseReason = "READY": SparseAvailable = True
  Exit Function
Failed:
  If Err.number = 18 Then Err.Raise 18
  FEMSparseReason = "DLL_ERROR_" & CStr(Err.number): Err.Clear
#Else
  FEMSparseReason = "WIN64_REQUIRED"
#End If
End Function

' 0=not selected/available, 1=solved, 2=discard this factor and use band fallback.
Public Function FEMSparseTryBandSolve(ByRef newFactor As Boolean) As Long
#If Win64 Then
  Dim eligible As Boolean, rc As Long, tolerance As Double
  On Error GoTo Failed
  If Not mStarted Then FEMSparseReset
  newFactor = False
  eligible = (P6ReadSetting("NATIVE_SPARSE_DIRECT", 0#) = 1#)
  If P6UseCSR Or P6NeedsFullNonsymmetric() Or P3HasJointElements Or FSActive Or P6MixedUP Or P6ConsolActive Then eligible = False
  If Not eligible Then
    If mUsed Then FEMSparseReleaseFactor: FEMSparseTryBandSolve = 2
    Exit Function
  End If
  If Not SparseAvailable() Then
    If mUsed Then FEMSparseReleaseFactor: FEMSparseTryBandSolve = 2
    Exit Function
  End If
  If mRejectedGeneration = P6TangentGeneration Then Exit Function
  If nDof < 1 Or lastDof <> nDof - 1 Or BandWidth < 0 Then GoTo Failed
  If LBound(OriginalMat, 1) <> 0 Or UBound(OriginalMat, 1) < lastDof Or LBound(OriginalMat, 2) <> 0 Or UBound(OriginalMat, 2) < BandWidth Then GoTo Failed
  If Not P6ForceBeforeBoundaryReady Or LBound(P6ForceBeforeBoundary) <> 0 Or UBound(P6ForceBeforeBoundary) < lastDof Then GoTo Failed
  If LBound(NodeCond) <> 0 Or UBound(NodeCond) < lastDof Or LBound(Disp) <> 0 Or UBound(Disp) < lastDof Then GoTo Failed
  If Not P6FactorReady Or mToken = 0 Or mFactorGeneration <> P6TangentGeneration Or mConstraintGeneration <> P3ConstraintGeneration Then
    FEMSparseReleaseFactor
    If mHasMappedApi And Not FaceSupportActive() And P6ScatterReady And P6ScatterN > 0 _
       And P6ScatterLastDof = lastDof And P6ScatterBand = BandWidth _
       And P6ScatterActiveGen = P3ActiveSetGen And P6ScatterRcm = P6RenumberingApplied Then
      If Not (mMappedLastValid And mMappedLastGen = P3ActiveSetGen And mMappedLastDof = lastDof _
              And mMappedLastBand = BandWidth And mMappedLastN = P6ScatterN And mMappedLastRcm = P6RenumberingApplied) Then
        If mHasSessionKeyApi Then mMappedSeq = SparseNextSessionKey() Else mMappedSeq = mMappedSeq + 1
        If mMappedSeq = 0 Then mMappedSeq = 1
        mMappedLastGen = P3ActiveSetGen: mMappedLastDof = lastDof: mMappedLastBand = BandWidth
        mMappedLastN = P6ScatterN: mMappedLastRcm = P6RenumberingApplied: mMappedLastValid = True
      End If
      rc = SparseFactorMapped(nDof, BandWidth, UBound(OriginalMat, 1) + 1, VarPtr(OriginalMat(0, 0)), VarPtr(NodeCond(0)), P6ScatterN, VarPtr(P6ScatterRow(0)), VarPtr(P6ScatterCol(0)), mMappedSeq, P6ReadSetting("SOLVER_MEMORY_LIMIT_MB", 512#) * 1048576#, mToken, VarPtr(mMetrics(0)))
    Else
      rc = SparseFactor(nDof, BandWidth, UBound(OriginalMat, 1) + 1, VarPtr(OriginalMat(0, 0)), VarPtr(NodeCond(0)), P6ReadSetting("SOLVER_MEMORY_LIMIT_MB", 512#) * 1048576#, mToken, VarPtr(mMetrics(0)))
    End If
    If rc <> 0 Then FEMSparseReason = "FACTOR_RC_" & CStr(rc): GoTo Failed
    newFactor = True: mFactorGeneration = P6TangentGeneration: mConstraintGeneration = P3ConstraintGeneration
    FEMSparseFactorCalls = FEMSparseFactorCalls + 1
    P6ProfFactorMs = P6ProfFactorMs + 1000# * mMetrics(4)
    P6SolverEvent "SPARSE_DIRECT_FACTOR", "scaled_min_D=" & CStr(mMetrics(0)) & ";nnz_L=" & CStr(mMetrics(2)) & ";seconds=" & CStr(mMetrics(4)) & ";estimated_bytes=" & CStr(mMetrics(5))
  End If
  tolerance = P6ReadSetting("SOLVER_TOLERANCE", 0.00000001)
  If tolerance > 0.0000000001 Then tolerance = 0.0000000001
  If tolerance < 0.00000000000001 Then tolerance = 0.00000000000001
  rc = SparseSolve(mToken, nDof, VarPtr(P6ForceBeforeBoundary(0)), VarPtr(Disp(0)), tolerance, VarPtr(Disp(0)), VarPtr(mMetrics(0)))
  If rc <> 0 Then FEMSparseReason = "SOLVE_RC_" & CStr(rc): GoTo Failed
  FEMSparseSolveCalls = FEMSparseSolveCalls + 1: mUsed = True: FEMSparseReason = "OK"
  P6ProfSolveMs = P6ProfSolveMs + 1000# * mMetrics(7)
  P6IterativeLastResidual = mMetrics(6): P6IterativeLastIterations = 0
  P6SolverMode = "SPARSE_LDLT": FEMSparseTryBandSolve = 1
  Exit Function
Failed:
  If Err.number = 18 Then Err.Raise 18
  If Err.number <> 0 Then FEMSparseReason = "VBA_ERROR_" & CStr(Err.number)
  Err.Clear
  P6SolverEvent "SPARSE_DIRECT_FALLBACK", FEMSparseReason
  FEMSparseReleaseFactor
  mRejectedGeneration = P6TangentGeneration
  FEMSparseTryBandSolve = 2
#End If
End Function

' Direct sparse LDLT for element-assembled SPD flow systems (GWSeepSolve, FSFlowSolve).
' Falls back cleanly to False whenever DLL is disabled/absent or rejects the system.
Public Function FEMSparseSolveElementsSPD(ByVal n As Long, ByVal ne As Long, ByVal mLocal As Long, _
    ByRef blocks() As Double, ByRef mapping() As Long, ByVal useActiveMask As Boolean, ByRef activeMask() As Double, _
    ByRef locked() As Boolean, ByRef rhs() As Double, ByRef prescribed() As Double, ByVal tol As Double, _
    ByRef solution() As Double) As Boolean
#If Win64 Then
  Dim lockedInt() As Long, flowMetrics(0 To 7) As Double, tok As LongLong
  Dim maskPtr As LongPtr, i As Long, rc As Long, ownToken As Boolean, solveTol As Double
  On Error GoTo FailedFlow
  If n < 1 Or ne < 1 Or mLocal < 1 Or mLocal > 16 Then Exit Function
  If Not mStarted Then FEMSparseReset
  If Not SparseAvailable() Then Exit Function
  If Not mHasElementsApi Then Exit Function
  solveTol = tol
  If solveTol > 0.000000000001 Then solveTol = 0.000000000001
  If solveTol < 0.00000000000001 Then solveTol = 0.00000000000001
  If mFlowCacheActive And mFlowToken <> 0 And mFlowN = n And mFlowNe = ne And mFlowMLocal = mLocal Then
    tok = mFlowToken
    ownToken = False
  Else
    ReDim lockedInt(0 To n - 1)
    For i = 0 To n - 1
      If locked(i) Then lockedInt(i) = 1
    Next i
    If useActiveMask Then
      maskPtr = VarPtr(activeMask(0))
    Else
      maskPtr = 0
    End If
    rc = SparseFactorElementsSPD(n, ne, mLocal, VarPtr(blocks(0, 0, 0)), VarPtr(mapping(0, 0)), maskPtr, VarPtr(lockedInt(0)), P6ReadSetting("SOLVER_MEMORY_LIMIT_MB", 512#) * 1048576#, tok, VarPtr(flowMetrics(0)))
    If rc <> 0 Or tok = 0 Then Exit Function
    If mFlowCacheActive Then
      If mFlowToken <> 0 Then SparseRelease mFlowToken
      mFlowToken = tok: mFlowN = n: mFlowNe = ne: mFlowMLocal = mLocal
      ownToken = False
    Else
      ownToken = True
    End If
  End If
  rc = SparseSolve(tok, n, VarPtr(rhs(0)), VarPtr(prescribed(0)), solveTol, VarPtr(solution(0)), VarPtr(flowMetrics(0)))
  If ownToken And tok <> 0 Then SparseRelease tok
  If rc <> 0 Then
    If mFlowCacheActive And tok = mFlowToken Then FEMSparseEndFlowCache: mFlowCacheActive = True
    Exit Function
  End If
  FEMSparseFlowSolveCalls = FEMSparseFlowSolveCalls + 1
  FEMSparseSolveElementsSPD = True
  Exit Function
FailedFlow:
  If Err.number = 18 Then Err.Raise 18
  On Error Resume Next
  If ownToken And tok <> 0 Then SparseRelease tok
  Err.Clear
#End If
End Function

' General nonsymmetric CSR solve. Zero means unavailable/rejected; the
' existing band/GMRES fallback and nonlinear force acceptance remain intact.
Public Function FEMSparseTryCSRLU() As Boolean
#If Win64 Then
  Dim rc As Long, tolerance As Double, metrics(0 To 7) As Double, availableBytes As Double, budgetText As String
  If P6ReadSetting("NATIVE_SPARSE_LU", 0#) <> 1# Then Exit Function
  If Not P6UseCSR Or Not P6CSRReady Or P6MixedUP Or FSActive Or P6ConsolActive Then Exit Function
  If Not mStarted Then FEMSparseReset
  If Not SparseAvailable() Then Exit Function
  If GetProcAddress(mHandle, "sfslu_solve_csr") = 0 Then Exit Function
  If GetProcAddress(mHandle, "sfslu_budget_diagnostics") = 0 Then
    P6SolverEvent "SPARSE_LU_FALLBACK", "factor_allocation_guard=UNAVAILABLE;budget_scope=SOLVER_WORK;process_rss_limit=False"
    Exit Function
  End If
  On Error GoTo Failed
  If nDof < 1 Or P6CSRNNZ < 1 Or lastDof <> nDof - 1 Then Exit Function
  If LBound(P6CSRRowPtr) <> 0 Or UBound(P6CSRRowPtr) <> nDof Then Exit Function
  If LBound(P6CSRColumnIndex) <> 0 Or UBound(P6CSRColumnIndex) < P6CSRNNZ - 1 Then Exit Function
  If LBound(P6CSRValues) <> 0 Or UBound(P6CSRValues) < P6CSRNNZ - 1 Then Exit Function
  tolerance = P6ReadSetting("SOLVER_TOLERANCE", 0.00000001)
  If tolerance > 0.0000000001 Then tolerance = 0.0000000001
  If tolerance < 0.00000000000001 Then tolerance = 0.00000000000001
  availableBytes = P6ReadSetting("SOLVER_MEMORY_LIMIT_MB", 512#) * 1048576# - P6CSRStorageBytes
  If availableBytes <= 0# Then
    P6SolverEvent "SPARSE_LU_FALLBACK", "factor_allocation_guard=NO_REMAINING_BUDGET;budget_scope=SOLVER_WORK;process_rss_limit=False"
    Exit Function
  End If
  rc = SparseLUSolve(nDof, P6CSRNNZ, VarPtr(P6CSRRowPtr(0)), VarPtr(P6CSRColumnIndex(0)), VarPtr(P6CSRValues(0)), VarPtr(force(0)), tolerance, availableBytes, VarPtr(Disp(0)), VarPtr(metrics(0)))
  budgetText = FEMSparseLUBudgetText()
  If rc <> 0 Then
    P6SolverEvent "SPARSE_LU_FALLBACK", "rc=" & CStr(rc) & ";" & budgetText
    Exit Function
  End If
  P6FactorizationCount = P6FactorizationCount + 1
  P6ProfFactorMs = P6ProfFactorMs + 1000# * metrics(4)
  P6ProfSolveMs = P6ProfSolveMs + 1000# * metrics(5)
  P6IterativeLastResidual = metrics(6): P6IterativeLastIterations = 0
  P6SolverEvent "SPARSE_LU_SOLVED", "true_relres=" & CStr(metrics(6)) & ";nnz_LU=" & CStr(metrics(2)) & ";estimated_bytes=" & CStr(metrics(3)) & ";factor_seconds=" & CStr(metrics(4)) & ";" & budgetText
  FEMSparseTryCSRLU = True
  Exit Function
Failed:
  If Err.number = 18 Then Err.Raise 18
  P6SolverEvent "SPARSE_LU_FALLBACK", "vba_error=" & CStr(Err.number)
  Err.Clear
#End If
End Function

Private Function FEMSparseLUBudgetText() As String
  FEMSparseLUBudgetText = "factor_allocation_guard=UNAVAILABLE;budget_scope=SOLVER_WORK;process_rss_limit=False"
#If Win64 Then
  Dim v(0 To 7) As Double
  On Error GoTo Missing
  If SparseLUBudget(VarPtr(v(0))) <> 0 Then Exit Function
  FEMSparseLUBudgetText = "factor_allocation_guard=ON;approved_peak_bytes=" & CStr(v(2)) & ";denied_bytes=" & CStr(v(3)) & ";numeric_compute_called=" & CStr(v(5)) & ";budget_scope=SOLVER_WORK;process_rss_limit=False"
Missing:
  If Err.Number = 18 Then Err.Raise 18
  Err.Clear
#End If
End Function


' Optional factorization of the existing column-scaled LM recovery equation.
' A missing export, resource rejection or failed true-normal-residual check
' returns -1 so the original band/VBA recovery remains available.
Public Function FEMSparseTryRegularized(ByVal n As Long, ByRef original() As Double, ByRef locked() As Long, ByRef rhs() As Double, ByRef result() As Double, ByVal damping As Double, ByVal tolerance As Double, ByRef normalResidual As Double, ByRef factorDone As Boolean, Optional ByVal reservedBytes As Double = 0#) As Long
  FEMSparseTryRegularized = -1
#If Win64 Then
  Dim rc As Long, metrics(0 To 7) As Double, availableBytes As Double, budgetText As String
  If P6ReadSetting("NATIVE_SPARSE_LM", 0#) <> 1# Then Exit Function
  If Not P6UseCSR Or Not P6CSRReady Or P6MixedUP Or FSActive Or P6ConsolActive Then Exit Function
  If Not mStarted Then FEMSparseReset
  If Not SparseAvailable() Then Exit Function
  If GetProcAddress(mHandle, "sfslu_regularized_csr") = 0 Then Exit Function
  If GetProcAddress(mHandle, "sfslm_budget_diagnostics") = 0 Then
    P6SolverEvent "SPARSE_LM_FALLBACK", "factor_allocation_guard=UNAVAILABLE;budget_scope=SOLVER_WORK;process_rss_limit=False"
    Exit Function
  End If
  On Error GoTo FailedLM
  If n < 1 Or n <> nDof Or P6CSRNNZ < 1 Then Exit Function
  If LBound(P6CSRRowPtr) <> 0 Or UBound(P6CSRRowPtr) <> n Then Exit Function
  If LBound(P6CSRColumnIndex) <> 0 Or UBound(P6CSRColumnIndex) < P6CSRNNZ - 1 Then Exit Function
  If LBound(original) <> 0 Or UBound(original) < P6CSRNNZ - 1 Then Exit Function
  If LBound(locked) <> 0 Or UBound(locked) < n - 1 Then Exit Function
  If LBound(rhs) <> 0 Or UBound(rhs) < n - 1 Or LBound(result) <> 0 Or UBound(result) < n - 1 Then Exit Function
  If Not P2IsFinite(reservedBytes) Or reservedBytes < 0# Then Exit Function
  availableBytes = P6ReadSetting("SOLVER_MEMORY_LIMIT_MB", 512#) * 1048576#
  If availableBytes > 0# Then
    availableBytes = availableBytes - reservedBytes
    If availableBytes <= 0# Then Exit Function
  End If
  rc = SparseRegularized(n, P6CSRNNZ, VarPtr(P6CSRRowPtr(0)), VarPtr(P6CSRColumnIndex(0)), VarPtr(original(0)), VarPtr(locked(0)), VarPtr(rhs(0)), damping, tolerance, availableBytes, VarPtr(result(0)), VarPtr(metrics(0)))
  budgetText = FEMSparseLMBudgetText()
  If rc <> 0 Then
    P6SolverEvent "SPARSE_LM_FALLBACK", "rc=" & CStr(rc) & ";" & budgetText
    Exit Function
  End If
  normalResidual = metrics(0): factorDone = (metrics(1) <> 0#)
  FEMSparseLMCalls = FEMSparseLMCalls + 1
  P6SolverEvent "SPARSE_LM_SOLVED", "damping=" & CStr(damping) & ";normal_relres=" & CStr(normalResidual) & ";nnz=" & CStr(metrics(2)) & ";estimated_bytes=" & CStr(metrics(3)) & ";factor_seconds=" & CStr(metrics(4)) & ";" & budgetText
  FEMSparseTryRegularized = 1
  Exit Function
FailedLM:
  If Err.number = 18 Then Err.Raise 18
  Err.Clear
#End If
End Function

Private Function FEMSparseLMBudgetText() As String
  FEMSparseLMBudgetText = "factor_allocation_guard=UNAVAILABLE;budget_scope=SOLVER_WORK;process_rss_limit=False"
#If Win64 Then
  Dim v(0 To 7) As Double
  On Error GoTo Missing
  If SparseLMBudget(VarPtr(v(0))) <> 0 Then Exit Function
  FEMSparseLMBudgetText = "factor_allocation_guard=ON;approved_peak_bytes=" & CStr(v(2)) & ";denied_bytes=" & CStr(v(3)) & ";symbolic_called=" & CStr(v(4)) & ";numeric_factor_called=" & CStr(v(5)) & ";symbolic_L_entries=" & CStr(v(6)) & ";budget_scope=SOLVER_WORK;process_rss_limit=False"
Missing:
  If Err.Number = 18 Then Err.Raise 18
  Err.Clear
#End If
End Function
