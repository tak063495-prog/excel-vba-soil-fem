Public Function P7CacheSelfTest() As String
  Dim r(0 To 2) As Double, sol(0 To 2) As Double, a(0 To 1) As Double, c(0 To 1) As Double
  Dim i As Long, tol As Double
  P7CacheSelfTest = "init"
  P7CacheReset True
  P7CacheAttempt True
  If Not mP7Attempt Then Exit Function
  tol = 0.000000000001
  ReDim P6FactoredBand(0 To 2, 0 To 1)
  P6FactoredBand(0, 0) = 4#: P6FactoredBand(1, 0) = 4#: P6FactoredBand(2, 0) = 4#
  P6FactoredBand(0, 1) = 1#: P6FactoredBand(1, 1) = 1#
  P6EnsurePackStorage 3, 1
  P6PackBand P6FactoredBand, P6Packed, P6PackRowOff, 3, 1
  P7CacheSelfTest = "factor"
  If Not P6BandFactor1D(P6Packed, P6PackRowOff, a, c, 3, 1, tol) Then Exit Function
  P7StoreFactor 1, 3, 1, tol
  P6Packed(0) = 123#
  P7CacheSelfTest = "reject"
  If P7LoadFactor(1, 3, 1, 2# * tol) Then Exit Function
  If P7LoadFactor(1, 3, 0, tol) Then Exit Function
  If P7LoadFactor(1, 2, 1, tol) Then Exit Function
  If P7LoadFactor(2, 3, 1, tol) Then Exit Function
  P6FactoredBand(1, 1) = 1.000000000001
  If P7LoadFactor(1, 3, 1, tol) Then Exit Function
  P6FactoredBand(1, 1) = 1#
  P7CacheSelfTest = "restore"
  If Not P7LoadFactor(1, 3, 1, tol) Then Exit Function
  If P6Packed(0) <> 4# Then Exit Function
  r(0) = 6#: r(1) = 12#: r(2) = 14#
  P7CacheSelfTest = "solve"
  If Not P6BandSolve1D(P6Packed, P6PackRowOff, r, sol, 3, 1, tol) Then Exit Function
  For i = 0 To 2
    If Abs(sol(i) - i - 1#) > 0.000000000001 Then Exit Function
  Next i
  P7CacheSelfTest = "reset"
  P7CacheReset False
  P7CacheAttempt True
  If P7LoadFactor(1, 3, 1, tol) Then Exit Function
  P7CacheSelfTest = "load cancellation"
  If Not P7CacheFaultTest(True, 18, tol) Then Exit Function
  P7CacheSelfTest = "store cancellation"
  If Not P7CacheFaultTest(False, 18, tol) Then Exit Function
  P7CacheSelfTest = "load allocation failure"
  If Not P7CacheFaultTest(True, 7, tol) Then Exit Function
  P7CacheSelfTest = "store allocation failure"
  If Not P7CacheFaultTest(False, 7, tol) Then Exit Function
  P7CacheSelfTest = "PASS"
End Function

Private Function P7CacheFaultTest(ByVal onLoad As Boolean, ByVal fault As Long, ByVal tol As Double) As Boolean
  Dim caught As Long, hit As Boolean
  P7CacheReset True: P7CacheAttempt True
  P6EnsurePackStorage 3, 1
  P3UserCancel = False: P3SearchFatal = False: P6FactorReady = True
  If onLoad Then
    P7StoreFactor 1, 3, 1, tol
    mInjectLoad = fault
    On Error Resume Next
    hit = P7LoadFactor(1, 3, 1, tol)
    caught = Err.number
  Else
    mInjectStore = fault
    On Error Resume Next
    P7StoreFactor 1, 3, 1, tol
    caught = Err.number
  End If
  Err.Clear
  On Error GoTo 0
  mInjectLoad = 0: mInjectStore = 0
  If hit Or mP7Attempt Or mP7CacheOn Or mP7Cache(1).n <> 0 Then Exit Function
  If fault = 18 Then
    If caught <> 18 Or Not P3UserCancel Or Not P3SearchFatal Or P6FactorReady Then Exit Function
    If onLoad And P6PackN <> 0 Then Exit Function
  Else
    If caught <> 0 Or P3UserCancel Or P3SearchFatal Or P6PackN <> 3 Then Exit Function
  End If
  P7CacheFaultTest = True
End Function
