Option Explicit
' Optional x64 native material kernels (soilfem_native_x64.dll next to the workbook).
' Coarse-grained: one call evaluates every element it can (material-point
' update, stresses, algorithmic tangent, internal force) directly on the Elem()
' array; one call builds every element tangent. The DLL stops at the first
' element it does not handle (joint, substepping, vertex return, finite-
' difference tangent, arithmetic error); VBA evaluates that element with the
' unchanged code and calls the DLL again. Logging, failures and fallback stay
' in VBA. NATIVE_DLL: AUTO = band DLL + material DLL, BAND = band DLL only, OFF.
#If Win64 Then
Private Declare PtrSafe Function LoadLibraryExW Lib "kernel32" (ByVal path As LongPtr, ByVal file As LongPtr, ByVal flags As Long) As LongPtr
Private Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal module As LongPtr, ByVal name As String) As LongPtr
Private Declare PtrSafe Function GetLastError Lib "kernel32" () As Long
Private Declare PtrSafe Function GetModuleHandleW Lib "kernel32" (ByVal name As LongPtr) As LongPtr
Private Declare PtrSafe Function GetModuleFileNameW Lib "kernel32" (ByVal module As LongPtr, ByVal buffer As LongPtr, ByVal size As Long) As Long
Private Declare PtrSafe Function SfmInit Lib "soilfem_native_x64.dll" Alias "sfm_init" () As Long
Private Declare PtrSafe Function SfmEvalWindowBytes Lib "soilfem_native_x64.dll" Alias "sfm_eval_window_bytes" () As Long
Private Declare PtrSafe Function SfmEvalWindow Lib "soilfem_native_x64.dll" Alias "sfm_eval_window" (ByVal params As LongPtr, ByVal kStart As Long, ByVal buffer As LongPtr, ByVal capacity As Long, ByVal continuing As Long) As Long
Private Declare PtrSafe Function SfmEval Lib "soilfem_native_x64.dll" Alias "sfm_eval" (ByVal params As LongPtr, ByVal kStart As Long) As Long
Private Declare PtrSafe Function SfmTangent Lib "soilfem_native_x64.dll" Alias "sfm_tangent" (ByVal params As LongPtr, ByVal doneFlags As LongPtr) As Long
Private Declare PtrSafe Function SfmIncPot Lib "soilfem_native_x64.dll" Alias "sfm_increment_potential" (ByVal params As LongPtr, ByVal matAssoc As LongPtr, ByVal targetForce As LongPtr, ByVal tDisp As LongPtr, ByVal incBase As LongPtr, ByVal nodeCond As LongPtr, ByVal disp As LongPtr, ByVal nDof As Long, ByRef outPot As Double) As Long
Private Declare PtrSafe Function SfmCapTan Lib "soilfem_native_x64.dll" Alias "sfm_capture_tangent" (ByVal params As LongPtr, ByVal factorSp As LongPtr, ByVal factorBranch As LongPtr) As Long
Private Declare PtrSafe Function SfmSmallTan Lib "soilfem_native_x64.dll" Alias "sfm_small_tangent_change" (ByVal params As LongPtr, ByVal factorSp As LongPtr, ByVal factorBranch As LongPtr, ByVal limitVal As Double) As Long
Private Declare PtrSafe Function SfmIncCap Lib "soilfem_native_x64.dll" Alias "sfm_increment_capture" (ByVal params As LongPtr, ByVal tDisp As LongPtr, ByVal commDisp As LongPtr, ByVal incData As LongPtr, ByVal incActive As LongPtr) As Long
Private Declare PtrSafe Function SfmPlasAcc Lib "soilfem_native_x64.dll" Alias "sfm_plastic_log_accept" (ByVal params As LongPtr, ByVal tDisp As LongPtr, ByVal commDisp As LongPtr, ByVal alwaysUpdated As Long, ByVal mTotal As LongPtr, ByVal mMult As LongPtr) As Long
Private Declare PtrSafe Function SfmMarkDirty Lib "soilfem_native_x64.dll" Alias "sfm_mark_restored_dirty" (ByVal params As LongPtr, ByVal elemGen As LongPtr, ByVal elemHg As LongPtr, ByVal wantGen As Long, ByVal wantHg As Integer) As Long
Private Declare PtrSafe Function SfmZeroElem Lib "soilfem_native_x64.dll" Alias "sfm_zero_elem_state" (ByVal params As LongPtr) As Long
Private mHandle As LongPtr
Private mOff(0 To 25) As LongLong
Private mPar(0 To 15) As LongLong
Private mOut(0 To 15) As LongLong
#End If
Private Const SFM_DLL As String = "soilfem_native_x64.dll"
Private Const SFM_API As Long = 4
Private Const SFM_MAT_STRIDE As Long = 16
Private mChecked As Boolean, mAvailable As Boolean, mReason As String
Private mMat() As Double
Private mMatCap As Long, mMatTableFresh As Boolean
Private mEvalVbaIndex As Long
Private mWindow() As Double, mWindowBytes As Long
Private mWindowActive As Boolean, mWindowContinue As Long
Private mWindowCalls As Long, mWindowHits As Long
Private mEvalDeclineCount As Long, mEvalSerialAfterDecline As Boolean, mEvalAttemptsAvailable As Boolean
Private mDone() As Integer
Private mTangentOK As Boolean, mDoneReady As Boolean
Public FEMMatEvalCalls As Long, FEMMatEvalElements As Long, FEMMatDeclines As Long
Public FEMMatDryWaterElements As Long
Public FEMMatSerialAfterDeclineCalls As Long, FEMMatEvalAttemptedElements As Double
Public FEMMatTangentCalls As Long, FEMMatTangentElements As Long, FEMMatFallbacks As Long
Public FEMMatDeclineReason(0 To 7) As Long

Public Sub FEMMatResetCounts()
  Dim i As Long
  FEMMatEvalCalls = 0: FEMMatEvalElements = 0: FEMMatDeclines = 0
  FEMMatDryWaterElements = 0
  mWindowCalls = 0: mWindowHits = 0
  mWindowActive = False: mWindowContinue = 0
  mWindowBytes = 0: Erase mWindow
  FEMMatSerialAfterDeclineCalls = 0: FEMMatEvalAttemptedElements = 0#: mEvalAttemptsAvailable = False
  FEMMatTangentCalls = 0: FEMMatTangentElements = 0: FEMMatFallbacks = 0
  FEMKernResetCounts
  For i = 0 To 7: FEMMatDeclineReason(i) = 0: Next i
End Sub

Public Sub FEMMatRefresh()
  mChecked = False: mAvailable = False: mTangentOK = False
  mMatCap = 0: mMatTableFresh = False
  FEMMatResetCounts
End Sub

Public Sub FEMMatBeginEvalPass()
  mMatTableFresh = False
  mEvalDeclineCount = 0: mEvalSerialAfterDecline = False
  mEvalVbaIndex = -1
  mWindowActive = False: mWindowContinue = 0
End Sub

' A new force pass must never see results from an earlier displacement vector.
' Retain the allocation, but only resume inside one dry pass after a point return.
Private Function FEMMatStartWindow() As Boolean
#If Win64 Then
  Dim bytes As Long
  If GWActive Or FEMGroundActive Or NumberOfElement < 512 Then Exit Function
  On Error GoTo Unavailable
  If mWindowBytes = 0 Then
    If Not FEMMatHasExport("sfm_eval_window_bytes") Then Exit Function
    If Not FEMMatHasExport("sfm_eval_window") Then Exit Function
    bytes = SfmEvalWindowBytes()
    If bytes <= 0 Or bytes > 4194304 Then Exit Function
    ReDim mWindow(0 To (bytes - 1) \ 8)
    mWindowBytes = bytes
  End If
  mWindowContinue = 0
  FEMMatStartWindow = True
  Exit Function
Unavailable:
  If Err.number = 18 Then Err.Raise 18
  Err.Clear
#End If
End Function

Public Function FEMMatStatusText() As String
  If FEMMatEvaluationAvailable() Then
    FEMMatStatusText = "NATIVE(" & SFM_DLL & ";eval_calls=" & CStr(FEMMatEvalCalls) & ";eval_elements=" & CStr(FEMMatEvalElements) & _
      ";declined=" & CStr(FEMMatDeclines) & "[joint=" & CStr(FEMMatDeclineReason(2)) & ",material=" & CStr(FEMMatDeclineReason(3)) & _
      ",substep=" & CStr(FEMMatDeclineReason(4)) & ",point=" & CStr(FEMMatDeclineReason(5)) & ",fp=" & CStr(FEMMatDeclineReason(6)) & _
      ",dof=" & CStr(FEMMatDeclineReason(7)) & "];tangent_calls=" & CStr(FEMMatTangentCalls) & ";tangent_elements=" & CStr(FEMMatTangentElements) & _
      ";fallback=" & CStr(FEMMatFallbacks) & ";dry_water_elements=" & CStr(FEMMatDryWaterElements) & ")"
    FEMMatStatusText = FEMMatStatusText & ";serial_after_decline=" & CStr(FEMMatSerialAfterDeclineCalls)
    If mWindowCalls > 0 Then FEMMatStatusText = FEMMatStatusText & ";window_calls=" & CStr(mWindowCalls) & ";window_resumes=" & CStr(mWindowHits)
    If mEvalAttemptsAvailable Then
      FEMMatStatusText = FEMMatStatusText & ";attempted_elements=" & CStr(FEMMatEvalAttemptedElements)
    Else
      FEMMatStatusText = FEMMatStatusText & ";attempted_elements=UNAVAILABLE"
    End If
  Else
    FEMMatStatusText = "VBA(" & mReason & ")"
  End If
End Function

' Optional hybrid evaluation: only exactly dry elements use the dry kernel.
' Wet/partially wet elements and coupled modes keep the original VBA update.
Public Function FEMMatEvaluationAvailable() As Boolean
  If P6ReadSetting("MC_ZERO_PSI_C0_TENSION_APEX", 0#) = 1# Then
    ' The existing native kernel declines vertex returns before committing an
    ' element. The original VBA update therefore still handles the composite
    ' apex. Regular elastic/spectral returns do not depend on that option.
    If P6ReadSetting("NATIVE_MC_APEX_FALLBACK", 0#) <> 1# Then mReason = "TENSION_APEX_VBA_MATERIAL": Exit Function
  End If
  If GWActive Then
    If P6ReadSetting("NATIVE_DRY_WATER", 0#) <> 1# Then mReason = "PHYSICAL_WATER_VBA_MATERIAL": Exit Function
    If FSActive Or P6MixedUP Or P6ConsolActive Then mReason = "COUPLED_WATER_VBA_MATERIAL": Exit Function
    FEMMatEvaluationAvailable = FEMMatAvailable(True)
  Else
    FEMMatEvaluationAvailable = FEMMatAvailable()
  End If
End Function

Public Function FEMMatAvailable(Optional ByVal algebraOnly As Boolean = False) As Boolean
  Dim path As String, loadedPath As String, size As Long, dllName As String
  Dim exportName As Variant
  If FEMGroundActive And Not algebraOnly Then mReason = "GROUND_MODEL_VBA_MATERIAL": Exit Function
  If GWActive And Not algebraOnly Then mReason = "PHYSICAL_WATER_VBA_MATERIAL": Exit Function
  If mChecked Then FEMMatAvailable = mAvailable: Exit Function
  mChecked = True: mAvailable = False
  On Error GoTo LoadFailed
  If FEMNativeModeText() <> "AUTO" And FEMNativeModeText() <> "MAT" Then mReason = FEMNativeModeText() & "_SELECTED": Exit Function
#If Win64 Then
  path = ThisWorkbook.path & Application.PathSeparator & SFM_DLL
  If Len(Dir$(path)) = 0 Then mReason = "DLL_NOT_FOUND": Exit Function
  dllName = SFM_DLL
  If mHandle = 0 Then mHandle = GetModuleHandleW(StrPtr(dllName))
  If mHandle <> 0 Then
    loadedPath = String$(32768, vbNullChar)
    size = GetModuleFileNameW(mHandle, StrPtr(loadedPath), Len(loadedPath))
    If size = 0 Or size >= Len(loadedPath) Then mReason = "DLL_PATH_UNVERIFIED": Exit Function
    If StrComp(left$(loadedPath, size), path, vbTextCompare) <> 0 Then mReason = "DLL_ALREADY_LOADED_OTHER_PATH": Exit Function
  Else
    mHandle = LoadLibraryExW(StrPtr(path), 0, &H1100)
  End If
  If mHandle = 0 Then mReason = "DLL_LOAD_FAILED_" & CStr(GetLastError()): Exit Function
  For Each exportName In Array("sfm_init", "sfm_eval", "sfm_tangent")
    If GetProcAddress(mHandle, CStr(exportName)) = 0 Then mReason = "DLL_ENTRY_MISSING_" & CStr(exportName): Exit Function
  Next exportName
  size = SfmInit()
  If size = -1 Then mReason = "VBA_RUNTIME_MSVCR100_NOT_LOADED": Exit Function
  If size <> SFM_API Then mReason = "DLL_API_MISMATCH_" & CStr(size): Exit Function
  If Not FEMMatBuildOffsets() Then Exit Function
  mReason = "OK"
  mAvailable = True
  FEMMatAvailable = True
#Else
  mReason = "NOT_WIN64"
#End If
  Exit Function
LoadFailed:
  If Err.number = 18 Then mChecked = False: Err.Raise 18 ' ユーザー中断は利用可否を確定せず呼出側へ送る
  mReason = "DLL_ERROR_" & CStr(Err.number)
  mAvailable = False
  FEMMatAvailable = False
  Err.Clear
End Function

Private Sub FEMMatDisable(ByVal why As String)
  mAvailable = False: mChecked = True: mReason = why
  FEMMatFallbacks = FEMMatFallbacks + 1
End Sub

#If Win64 Then
' Member offsets of Element_Data measured with VarPtr (no layout assumption).
Private Function FEMMatBuildOffsets() As Boolean
  Dim b As LongPtr, i As Long
  FEMMatBuildOffsets = False
  ' Not cached: the mesh may not be loaded yet on the first query.
  If NumberOfElement < 1 Then mReason = "NO_ELEMENTS": mChecked = False: Exit Function
  b = VarPtr(Elem(0))
  If NumberOfElement >= 2 Then mOff(0) = VarPtr(Elem(1)) - b Else mOff(0) = 0
  mOff(1) = VarPtr(Elem(0).u(0)) - b
  mOff(2) = VarPtr(Elem(0).MatNo) - b
  mOff(3) = VarPtr(Elem(0).elnode(0)) - b
  mOff(4) = VarPtr(Elem(0).bMat(0, 0, 0)) - b
  mOff(5) = VarPtr(Elem(0).Smat(0, 0, 0)) - b
  mOff(6) = VarPtr(Elem(0).Spmat(0, 0, 0)) - b
  mOff(7) = VarPtr(Elem(0).Stmat(0, 0)) - b
  mOff(8) = VarPtr(Elem(0).mStmat(0, 0)) - b
  mOff(9) = VarPtr(Elem(0).P2PlasticStrain(0, 0)) - b
  mOff(10) = VarPtr(Elem(0).P2PlasticMultiplier(0)) - b
  mOff(11) = VarPtr(Elem(0).P2YieldFunction(0)) - b
  mOff(12) = VarPtr(Elem(0).P2Yielded(0)) - b
  mOff(13) = VarPtr(Elem(0).P2PrincipalStress(0, 0)) - b
  mOff(14) = VarPtr(Elem(0).P2LastSuccessfulSubsteps(0)) - b
  mOff(15) = VarPtr(Elem(0).P2EasySubstepStreak(0)) - b
  mOff(16) = VarPtr(Elem(0).Dpmat(0, 0, 0)) - b
  mOff(17) = VarPtr(Elem(0).kmat(0, 0)) - b
  mOff(18) = VarPtr(Elem(0).dj(0)) - b
  mOff(19) = VarPtr(Elem(0).ElmWeight) - b
  mOff(20) = VarPtr(Elem(0).HourglassModeCount) - b
  mOff(21) = VarPtr(Elem(0).HourglassScale) - b
  mOff(22) = VarPtr(Elem(0).HourglassMode(0, 0)) - b
  mOff(23) = VarPtr(Elem(0).IsJoint) - b
  mOff(24) = VarPtr(Elem(0).SpmatValid(0)) - b
  mOff(25) = VarPtr(Elem(0).TangentDirty) - b
  ' Layout checks: column-major inline arrays, 2-byte Boolean, 4-byte Long.
  If VarPtr(Elem(0).bMat(1, 0, 0)) - VarPtr(Elem(0).bMat(0, 0, 0)) <> 8 Then mReason = "LAYOUT_BMAT": Exit Function
  If VarPtr(Elem(0).bMat(0, 1, 0)) - VarPtr(Elem(0).bMat(0, 0, 0)) <> 24 Then mReason = "LAYOUT_BMAT_COL": Exit Function
  If VarPtr(Elem(0).Stmat(0, 1)) - VarPtr(Elem(0).Stmat(0, 0)) <> 136 Then mReason = "LAYOUT_STMAT": Exit Function
  If VarPtr(Elem(0).P2Yielded(1)) - VarPtr(Elem(0).P2Yielded(0)) <> 2 Then mReason = "LAYOUT_BOOLEAN": Exit Function
  If VarPtr(Elem(0).elnode(1)) - VarPtr(Elem(0).elnode(0)) <> 4 Then mReason = "LAYOUT_LONG": Exit Function
  If VarPtr(Elem(0).HourglassMode(0, 1)) - VarPtr(Elem(0).HourglassMode(0, 0)) <> 32 Then mReason = "LAYOUT_HGMODE": Exit Function
  If VarPtr(Elem(0).kmat(0, 1)) - VarPtr(Elem(0).kmat(0, 0)) <> 128 Then mReason = "LAYOUT_KMAT": Exit Function
  For i = 1 To 25
    If mOff(i) < 0 Or (NumberOfElement >= 2 And mOff(i) >= mOff(0)) Then mReason = "LAYOUT_OFFSET_" & CStr(i): Exit Function
  Next i
  FEMMatBuildOffsets = True
End Function

Private Sub FEMMatBuildMaterialTable(Optional ByVal reuseIfFresh As Boolean = False)
  Dim i As Long, n As Long, o As Long
  Dim homogeneousC0Native As Boolean
  n = UBound(Material) + 1
  If reuseIfFresh And mMatTableFresh And mMatCap = n Then
    mPar(9) = VarPtr(mMat(0))
    mPar(10) = n
    Exit Sub
  End If
  If mMatCap <> n Then
    ReDim mMat(0 To n * SFM_MAT_STRIDE - 1)
    mMatCap = n
  End If
  homogeneousC0Native = FEMMatHasExport("sfm_c0_normalization")
  For i = 0 To n - 1
    o = i * SFM_MAT_STRIDE
    mMat(o) = 0#
    If i < NumberOfMaterial Then
      If Material(i).MaterialCacheReady And Material(i).kind <> "STRUCT_ELASTIC" Then mMat(o) = 1#
      ' API 4 DLLs predating stress normalization must use the corrected VBA
      ' update for c=0, psi=0. Their tangent/assembly kernels remain eligible.
      If Not homogeneousC0Native And Material(i).cohesion = 0# And Material(i).fai > 0# And Material(i).psai = 0# Then mMat(o) = 0#
    End If
    mMat(o + 1) = Material(i).ElasticD00
    mMat(o + 2) = Material(i).ElasticD01
    mMat(o + 3) = Material(i).ElasticD22
    mMat(o + 4) = Material(i).SinFriction
    mMat(o + 5) = Material(i).CosFriction
    mMat(o + 6) = Material(i).SinDilation
    mMat(o + 7) = Material(i).young
    mMat(o + 8) = Material(i).Poisson
    mMat(o + 9) = Material(i).cohesion
    mMat(o + 10) = Material(i).thickness
    mMat(o + 11) = Material(i).weight
  Next i
  mMatTableFresh = True
  mPar(9) = VarPtr(mMat(0))
  mPar(10) = n
End Sub

Private Sub FEMMatCommonParams(ByVal flags As Long, Optional ByVal reuseMatTable As Boolean = False)
  Dim i As Long
  mPar(0) = VarPtr(Elem(0))
  mPar(1) = VarPtr(mOff(0))
  mPar(2) = NumberOfElement
  mPar(6) = 0: mPar(7) = 0: mPar(8) = -1
  If P3ElementActiveReady Then
    mPar(6) = VarPtr(P3ElementActive(LBound(P3ElementActive)))
    mPar(7) = LBound(P3ElementActive): mPar(8) = UBound(P3ElementActive)
  End If
  FEMMatBuildMaterialTable reuseMatTable
  mPar(12) = flags
  mPar(13) = VarPtr(mOut(0))
  mPar(14) = VarPtr(P6GaussN(0, 0))
  For i = 0 To 15: mOut(i) = 0: Next i
  mOut(8) = -1
End Sub
#End If

' Evaluates elements kStart.. natively. Returns the first element index that
' VBA must evaluate (NumberOfElement when all done). Never raises.
Public Function FEMMatEval(ByVal kStart As Long, ByRef incrementBase() As Double, ByVal flags As Long, Optional ByVal reuseMatTable As Boolean = False) As Long
  Dim r As Long, reason As Long, runEnd As Long
  FEMMatEval = kStart
  If Not FEMMatEvaluationAvailable() Then Exit Function
  If kStart < 0 Or kStart >= NumberOfElement Then Exit Function
  ' The caller advances to the first uncommitted element after a successful
  ' prefix. Route an already declined element directly to its VBA update.
  If mEvalSerialAfterDecline And mEvalVbaIndex = kStart Then
    mEvalVbaIndex = -1
    Exit Function
  End If
  runEnd = NumberOfElement
  ' Below sfm_eval's parallel threshold (128) the DLL commits in order
  ' and stops at the first decline without computing any later elements.
  ' Keep wet scans single-element so a rejected dry prefix is never rescanned.
  If mEvalSerialAfterDecline And Not mWindowActive Then
    If runEnd - kStart > 127 Then runEnd = kStart + 127
  End If
  If GWActive Then
    If Not GWNativeDryElement(kStart) Then Exit Function
    runEnd = kStart + 1
    Do While Not mEvalSerialAfterDecline And runEnd < NumberOfElement
      If Not GWNativeDryElement(runEnd) Then Exit Do
      runEnd = runEnd + 1
    Loop
  End If
#If Win64 Then
  On Error GoTo Failed
  If LBound(TDisp) <> 0 Or LBound(incrementBase) <> 0 Or LBound(iNForce) <> 0 Then Exit Function
  If (flags And 2) <> 0 Then
    If LBound(P3ActivePlasticPoint, 1) <> 0 Or UBound(P3ActivePlasticPoint, 1) <> 3 Or LBound(P3ActivePlasticPoint, 2) <> 0 Or UBound(P3ActivePlasticPoint, 2) < NumberOfElement - 1 Then Exit Function
  End If
  ' Wet-mode VBA reevaluates the constitutive law even at zero strain.
  If GWActive Then flags = flags And Not 1
  FEMMatCommonParams flags, reuseMatTable
  mPar(2) = runEnd
  mPar(3) = VarPtr(TDisp(0))
  mPar(4) = VarPtr(incrementBase(0))
  mPar(5) = VarPtr(iNForce(0))
  mPar(11) = 0
  If (flags And 2) <> 0 Then mPar(11) = VarPtr(P3ActivePlasticPoint(0, 0))
  mPar(15) = UBound(TDisp)
  If UBound(incrementBase) < mPar(15) Then mPar(15) = UBound(incrementBase)
  If UBound(iNForce) < mPar(15) Then mPar(15) = UBound(iNForce)
  If mWindowActive Then
    r = SfmEvalWindow(VarPtr(mPar(0)), kStart, VarPtr(mWindow(0)), mWindowBytes, mWindowContinue)
    If r < 0 Then
      ' A rejected buffer has committed nothing. Use the old bounded call.
      mWindowActive = False
      If runEnd - kStart > 127 Then runEnd = kStart + 127
      mPar(2) = runEnd
    Else
      mWindowContinue = 1
      mWindowCalls = mWindowCalls + 1
      If mOut(11) > 0 Then mWindowHits = mWindowHits + 1
    End If
  End If
  If Not mWindowActive Then r = SfmEval(VarPtr(mPar(0)), kStart)
  If r < kStart Or r > runEnd Then FEMMatDisable "EVAL_RC_" & CStr(r): Exit Function
  FEMMatEvalCalls = FEMMatEvalCalls + 1
  If mEvalSerialAfterDecline And Not mWindowActive Then FEMMatSerialAfterDeclineCalls = FEMMatSerialAfterDeclineCalls + 1
  ' Optional API-4 diagnostic slot; older DLLs leave it zero.
  If mOut(10) > 0 Then
    mEvalAttemptsAvailable = True
    FEMMatEvalAttemptedElements = FEMMatEvalAttemptedElements + CDbl(mOut(10))
  End If
  If mOut(7) > 0 Then
    FEMMatEvalElements = FEMMatEvalElements + CLng(mOut(7))
    If GWActive Then FEMMatDryWaterElements = FEMMatDryWaterElements + CLng(mOut(7))
    AccelMaterialCalls = AccelMaterialCalls + CLng(mOut(0))
    AccelSubstepCalls(0) = AccelSubstepCalls(0) + CLng(mOut(1))
    AccelMaterialSuccess = AccelMaterialSuccess + CLng(mOut(2))
    P3ElasticFastCount = P3ElasticFastCount + CLng(mOut(3))
    P3PlasticStateChangeCount = P3PlasticStateChangeCount + CLng(mOut(4))
    P3PlasticPointUpdateCount = P3PlasticPointUpdateCount + CLng(mOut(5))
    P3ActivePlasticPointCount = P3ActivePlasticPointCount + CLng(mOut(6))
  End If
  If mOut(8) >= 0 Then FailureElement = CLng(mOut(8))
  If r < runEnd Then
    If mEvalSerialAfterDecline And r > kStart Then mEvalVbaIndex = r
    mEvalDeclineCount = mEvalDeclineCount + 1
    If mEvalDeclineCount >= 2 Then mEvalSerialAfterDecline = True
    FEMMatDeclines = FEMMatDeclines + 1
    reason = CLng(mOut(9))
    If reason <> 5 Then
      mWindowActive = False
    ElseIf mEvalDeclineCount = 2 And mEvalSerialAfterDecline Then
      mWindowActive = FEMMatStartWindow()
    End If
    If reason >= 0 And reason <= 7 Then FEMMatDeclineReason(reason) = FEMMatDeclineReason(reason) + 1
  End If
  FEMMatEval = r
  Exit Function
Failed:
  If Err.number = 18 Then Err.Raise 18 ' ユーザー中断はDLL無効化・VBA代替へ進めず呼出側へ送る
  FEMMatDisable "EVAL_ERR_" & CStr(Err.number)
  Err.Clear
#End If
End Function

' Builds kmat/ElmWeight for every eligible element. False = VBA builds all.
Public Function FEMMatTangent(ByVal elasticCorrection As Boolean, ByVal inconsistent As Boolean) As Boolean
  Dim rc As Long, flags As Long
  mTangentOK = False
  FEMMatTangent = False
  ' Pure integration of the already evaluated Spmat. No stress/water update.
  If Not FEMMatAvailable(True) Then Exit Function
#If Win64 Then
  On Error GoTo Failed
  If elasticCorrection Then flags = flags Or 8
  If inconsistent Then flags = flags Or 16
  FEMMatCommonParams flags
  mPar(3) = 0: mPar(4) = 0: mPar(5) = 0: mPar(11) = 0: mPar(15) = -1
  If mDoneReady Then
    If UBound(mDone) <> NumberOfElement - 1 Then mDoneReady = False
  End If
  If Not mDoneReady Then ReDim mDone(0 To NumberOfElement - 1): mDoneReady = True
  rc = SfmTangent(VarPtr(mPar(0)), VarPtr(mDone(0)))
  FEMMatTangentCalls = FEMMatTangentCalls + 1
  If rc <> 0 Then FEMMatFallbacks = FEMMatFallbacks + 1: Exit Function
  FEMMatTangentElements = FEMMatTangentElements + CLng(mOut(10))
  mTangentOK = True
  FEMMatTangent = True
  Exit Function
Failed:
  If Err.number = 18 Then Err.Raise 18 ' ユーザー中断はDLL無効化・VBA代替へ進めず呼出側へ送る
  FEMMatDisable "TANGENT_ERR_" & CStr(Err.number)
  Err.Clear
#End If
End Function

#If Win64 Then
Public Function FEMMatOffset(ByVal i As Long) As LongLong
  FEMMatOffset = mOff(i)
End Function
Public Function FEMMatDonePtr() As LongPtr
  FEMMatDonePtr = 0
  If mTangentOK And mDoneReady Then FEMMatDonePtr = VarPtr(mDone(0))
End Function
Public Function FEMMatParamsPtr() As LongPtr
  FEMMatCommonParams 0
  FEMMatParamsPtr = VarPtr(mPar(0))
End Function
#End If

Public Function FEMMatTangentDone(ByVal k As Long) As Boolean
  If Not mTangentOK Then Exit Function
  FEMMatTangentDone = (mDone(k) <> 0)
End Function

Public Function FEMMatHasExport(ByVal exportName As String) As Boolean
#If Win64 Then
  If mHandle = 0 Then Exit Function
  FEMMatHasExport = (GetProcAddress(mHandle, exportName) <> 0)
#End If
End Function

' Phase 4A: native P3IncrementPotential (0 = valid & computed, 1 = not eligible, -1 = fallback to VBA).
Public Function FEMMatIncrementPotential(ByRef incrementBase() As Double, ByRef targetForce() As Double, ByRef potential As Double) As Long
  FEMMatIncrementPotential = -1
#If Win64 Then
  Dim matAssoc() As Long, m As Long, rc As Long
  If Not FEMMatAvailable(True) Then Exit Function
  If Not FEMMatHasExport("sfm_increment_potential") Then Exit Function
  If NumberOfElement < 1 Or lastDof < 0 Or NumberOfMaterial < 1 Then Exit Function
  On Error GoTo FailedPot
  ReDim matAssoc(0 To NumberOfMaterial - 1)
  For m = 0 To NumberOfMaterial - 1
    If Abs(Material(m).fai - Material(m).psai) <= 0.000000001 Then matAssoc(m) = 1
  Next m
  FEMMatCommonParams 0, True
  rc = SfmIncPot(VarPtr(mPar(0)), VarPtr(matAssoc(0)), VarPtr(targetForce(0)), VarPtr(TDisp(0)), VarPtr(incrementBase(0)), VarPtr(NodeCond(0)), VarPtr(Disp(0)), lastDof + 1, potential)
  If rc = 0 Or rc = 1 Then FEMMatIncrementPotential = rc
  Exit Function
FailedPot:
  If Err.number = 18 Then Err.Raise 18
  Err.Clear
#End If
End Function

Public Function FEMMatCaptureTangent(ByRef factorSp() As Double, ByRef factorBranch() As Byte) As Boolean
#If Win64 Then
  If Not FEMMatAvailable(True) Then Exit Function
  If Not FEMMatHasExport("sfm_capture_tangent") Then Exit Function
  If NumberOfElement < 1 Then Exit Function
  On Error GoTo FailedCap
  FEMMatCommonParams 0, True
  If SfmCapTan(VarPtr(mPar(0)), VarPtr(factorSp(0, 0, 0, 0)), VarPtr(factorBranch(0, 0))) = 0 Then
    FEMMatCaptureTangent = True
  End If
  Exit Function
FailedCap:
  If Err.number = 18 Then Err.Raise 18
  Err.Clear
#End If
End Function

' Returns: 1 = OK (small change), 0 = rejected (gateReason set), -1 = fallback to VBA.
Public Function FEMMatSmallTangentChange(ByRef factorSp() As Double, ByRef factorBranch() As Byte, ByVal limitVal As Double, ByRef gateReason As String) As Long
  FEMMatSmallTangentChange = -1
#If Win64 Then
  Dim rc As Long
  If Not FEMMatAvailable(True) Then Exit Function
  If Not FEMMatHasExport("sfm_small_tangent_change") Then Exit Function
  If NumberOfElement < 1 Then Exit Function
  On Error GoTo FailedSmall
  FEMMatCommonParams 0, True
  rc = SfmSmallTan(VarPtr(mPar(0)), VarPtr(factorSp(0, 0, 0, 0)), VarPtr(factorBranch(0, 0)), limitVal)
  If rc = 0 Then
    gateReason = "OK": FEMMatSmallTangentChange = 1
  ElseIf rc = 1 Then
    gateReason = "MATERIAL_BRANCH": FEMMatSmallTangentChange = 0
  ElseIf rc = 2 Then
    gateReason = "TANGENT_CHANGE": FEMMatSmallTangentChange = 0
  End If
  Exit Function
FailedSmall:
  If Err.number = 18 Then Err.Raise 18
  Err.Clear
#End If
End Function

Public Function FEMMatIncrementCapture(ByRef incData() As Double, ByRef incActive() As Boolean) As Boolean
#If Win64 Then
  If Not FEMMatAvailable(True) Then Exit Function
  If Not FEMMatHasExport("sfm_increment_capture") Then Exit Function
  If NumberOfElement < 1 Or lastDof < 0 Then Exit Function
  On Error GoTo FailedIncCap
  FEMMatCommonParams 0, True
  If SfmIncCap(VarPtr(mPar(0)), VarPtr(TDisp(0)), VarPtr(P3CommittedDisp(0)), VarPtr(incData(0, 0, 0)), VarPtr(incActive(0))) = 0 Then
    FEMMatIncrementCapture = True
  End If
  Exit Function
FailedIncCap:
  If Err.number = 18 Then Err.Raise 18
  Err.Clear
#End If
End Function

Public Function FEMMatPlasticLogAccept(ByVal alwaysUpdated As Boolean, ByRef mTotal() As Double, ByRef mMult() As Double) As Boolean
#If Win64 Then
  If Not FEMMatAvailable(True) Then Exit Function
  If Not FEMMatHasExport("sfm_plastic_log_accept") Then Exit Function
  If NumberOfElement < 1 Or lastDof < 0 Then Exit Function
  On Error GoTo FailedPlas
  FEMMatCommonParams 0, True
  If SfmPlasAcc(VarPtr(mPar(0)), VarPtr(TDisp(0)), VarPtr(P3CommittedDisp(0)), IIf(alwaysUpdated, 1, 0), VarPtr(mTotal(0, 0, 0)), VarPtr(mMult(0, 0))) = 0 Then
    FEMMatPlasticLogAccept = True
  End If
  Exit Function
FailedPlas:
  If Err.number = 18 Then Err.Raise 18
  Err.Clear
#End If
End Function

Public Function FEMMatMarkRestoredDirty(ByRef elemGen() As Long, ByRef elemHg() As Integer, ByVal wantGen As Long, ByVal wantHg As Integer) As Boolean
#If Win64 Then
  If Not FEMMatAvailable(True) Then Exit Function
  If Not FEMMatHasExport("sfm_mark_restored_dirty") Then Exit Function
  If NumberOfElement < 1 Then Exit Function
  On Error GoTo FailedMark
  FEMMatCommonParams 0, True
  If SfmMarkDirty(VarPtr(mPar(0)), VarPtr(elemGen(0)), VarPtr(elemHg(0)), wantGen, wantHg) = 0 Then
    FEMMatMarkRestoredDirty = True
  End If
  Exit Function
FailedMark:
  If Err.number = 18 Then Err.Raise 18
  Err.Clear
#End If
End Function

Public Function FEMMatZeroElemState() As Boolean
#If Win64 Then
  If Not FEMMatAvailable(True) Then Exit Function
  If Not FEMMatHasExport("sfm_zero_elem_state") Then Exit Function
  If NumberOfElement < 1 Then Exit Function
  On Error GoTo FailedZero
  FEMMatCommonParams 0, True
  If SfmZeroElem(VarPtr(mPar(0))) = 0 Then FEMMatZeroElemState = True
  Exit Function
FailedZero:
  If Err.number = 18 Then Err.Raise 18
  Err.Clear
#End If
End Function
