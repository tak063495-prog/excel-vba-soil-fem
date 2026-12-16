Option Explicit

Private mAccelAttemptFailure As String
Private mP7ProbeEnabled As Boolean, mP7ProbeUsed As Boolean, mP7FixedEligible As Boolean
Private mP7SearchMode As String, mP7SearchActive As Boolean, mP7CanDefer As Boolean
Private mP7CanStop As Boolean
' Only a full SRM pass can publish an initial increment for a higher Fs.
Private mP8Inherit As Boolean, mP8Predict As Boolean, mP8Verify As Boolean
Private mP8PassFs As Double, mP8PassStep As Double, mP8TrialStep As Double
Private mP8ShortcutAccepted As Boolean
Public P7FosStalledFs As Double
Private mP7History(1 To 19) As Double, mP7HistoryCount As Long, mP7Collect As Boolean
' BEGIN_P7_PROGRESS_DECLARATIONS
Private Type P7ProgressState
  mode As String
  accepted As Long
  previousLambda As Double
  previousNewton As Long
  firstStep As Double
  h(1 To 8) As Double
  residual(1 To 8) As Double
  windowNewton As Long
  costs(1 To 3) As Long
  streak As Long
  reported As Boolean
End Type
Private mP7Progress As P7ProgressState
' END_P7_PROGRESS_DECLARATIONS
Private mAcceptedStaticResume As Boolean
Private mSrmWaterState As Object
Private mLineSearchFailure As String, mLineSearchTries As Long, mLineSearchMaterialRejects As Long
Private mLineSearchBestQ As Double
' BEGIN_VERIFIED_FAILURE_DECLARATIONS
Private mVerifiedFailurePending As Object, mVerifiedFailureActive As Object
Private mVerifiedFailureReuseCount As Long
' END_VERIFIED_FAILURE_DECLARATIONS


' P2 constitutive update, P3 Newton / stages / SRM.
Private mAAReady As Boolean, mAAFactor As Long
Private mAAX() As Double, mAAF() As Double
Private V3CostSearchEnabled As Boolean, V3BracketStep As Long
Private V3LastPassCostSec As Double, V3LastFailCostSec As Double
Private V3PassCostSamples As Long, V3FailCostSamples As Long
Private V3TrialStartedAt As Double
Private mElasticKmatGen As Long, mElasticKmatHgGen As Long, mElasticKmatReady As Boolean
Private mElemKmatElasticGen() As Long, mElemKmatElasticHg() As Integer
Private mLastTangentApplyHg As Integer, mRestoredDirtyFlag As Boolean
' A separate cache of the constant elastic operand, never the plastic tangent.
Private mApexElasticK() As Double, mApexElasticKey() As Double
Private mApexElasticValid() As Boolean, mApexElasticReady As Boolean
Private mApexElasticGateReady As Boolean, mApexElasticGateOK As Boolean
Private mApexElasticN As Long, mApexElasticHgGen As Long
Private mApexElasticBuilds As Double, mApexElasticHits As Double

' This release uses total stress; transient pore-water-pressure/consolidation
' is deliberately unsupported. Reject its hidden switch before building state.
Public Sub FEMValidateAnalysisScope()
  Dim messageText As String
  If P6ReadSetting("CONSOL_ENABLE", 0#) = 0# Then Exit Sub
  messageText = "旧CONSOL_ENABLE経路は未対応です。CONSOL_ENABLE=0とし、飽和時間圧密は工程別FIXED_STRESSを設定してください。"
  SetAnalysisFailure RESULT_INPUT_ERROR, messageText, vbObjectError + 3098, -1, -1, 0, 0
  Err.Raise vbObjectError + 3098, "FEMValidateAnalysisScope", messageText
End Sub
Public Function P3MaterialIsJoint(ByVal materialIndex As Long) As Boolean
  P3MaterialIsJoint = (P6MaterialKindOf(materialIndex) = "JOINT")
End Function

Public Function P3ElementIsJoint(ByVal elementId As Long) As Boolean
  P3ElementIsJoint = False
  If elementId < 0 Or elementId > NumberOfElement - 1 Then Exit Function
  P3ElementIsJoint = Elem(elementId).IsJoint
End Function

Private Function P3LastOriginIndex(ByVal beforeIndex As Long) As Long
  Dim i As Long, lastI As Long
  P3LastOriginIndex = 0
  lastI = beforeIndex
  If lastI > P3StageN Then lastI = P3StageN
  For i = 1 To lastI
    If P3StageOn(i) Then
      If P3StageKind(i) = "RESET_U" Or P3StageKind(i) = "RESET_STRESS" Or P3StageKind(i) = "MATSET" Then
        P3LastOriginIndex = i
      End If
    End If
  Next i
End Function

' Copy current active set, NodeCond, boundary disp and locked loads. Called after RESET_U / RESET_STRESS / MATSET.
Private Sub P3CaptureReplayOrigin()
  Dim i As Long, boundN As Long, boundF As Long, boundLsw As Long, boundLap As Long
  P3OriginSnapReady = False
  If NumberOfElement <= 0 Or lastDof < 0 Then Exit Sub
  If Not P3ElementActiveReady Then P3InitElementActive
  ReDim P3OriginElementActive(0 To NumberOfElement - 1)
  For i = 0 To NumberOfElement - 1
    P3OriginElementActive(i) = P3ElementActive(i)
  Next i
  ReDim P3OriginNodeCond(lastDof)
  ReDim P3OriginBoundaryDisp(lastDof)
  ReDim P3OriginAppliedForce(lastDof)
  ReDim P3OriginLockedSW(lastDof)
  ReDim P3OriginLockedAP(lastDof)
  boundN = -1: boundF = -1: boundLsw = -1: boundLap = -1
  On Error Resume Next
  boundN = UBound(P3BoundaryDisp)
  boundF = UBound(P3AppliedForce)
  boundLsw = UBound(P3LockedSelfWeight)
  boundLap = UBound(P3LockedApplied)
  Err.Clear
  On Error GoTo 0
  For i = 0 To lastDof
    P3OriginNodeCond(i) = NodeCond(i)
    If boundN = lastDof Then P3OriginBoundaryDisp(i) = P3BoundaryDisp(i)
    If boundF = lastDof Then P3OriginAppliedForce(i) = P3AppliedForce(i)
    If boundLsw = lastDof Then P3OriginLockedSW(i) = P3LockedSelfWeight(i)
    If boundLap = lastDof Then P3OriginLockedAP(i) = P3LockedApplied(i)
  Next i
  P3OriginHasGravity = P3PlanHasGravity
  P3OriginHasApply = P3PlanHasApply
  P3OriginSnapReady = True
End Sub

' Restore the captured origin, bump ActiveSetGen, then reassemble self-weight. No-op if OriginSnapReady is False.
Private Sub P3RestoreReplayOrigin()
  Dim i As Long
  If Not P3OriginSnapReady Then Exit Sub
  If NumberOfElement <= 0 Or lastDof < 0 Then Exit Sub
  If UBound(P3OriginElementActive) <> NumberOfElement - 1 Then Exit Sub
  If UBound(P3OriginNodeCond) <> lastDof Then Exit Sub
  ReDim P3ElementActive(0 To NumberOfElement - 1)
  For i = 0 To NumberOfElement - 1
    P3ElementActive(i) = P3OriginElementActive(i)
  Next i
  P3ElementActiveReady = True
  P3ActiveSetGen = P3ActiveSetGen + 1
  If P3ActiveSetGen <= 0 Then P3ActiveSetGen = 1
  P3LoadIndexReady = False
  P6ScatterReady = False
  ReDim P3LockedSelfWeight(lastDof)
  ReDim P3LockedApplied(lastDof)
  ReDim P3AppliedForce(lastDof)
  For i = 0 To lastDof
    NodeCond(i) = P3OriginNodeCond(i)
    P3BoundaryDisp(i) = P3OriginBoundaryDisp(i)
    P3AppliedForce(i) = P3OriginAppliedForce(i)
    P3LockedSelfWeight(i) = P3OriginLockedSW(i)
    P3LockedApplied(i) = P3OriginLockedAP(i)
  Next i
  P3PlanHasGravity = P3OriginHasGravity
  P3PlanHasApply = P3OriginHasApply
  P3HoldOrphanDofs
  P3AssembleSelfWeightOnly
End Sub

' Zero displacements and plastic history for an SRM trial. Must NOT reset CurrentStrengthFactor / FSS.
Private Sub P3ZeroTrialKinematics()
  Dim i As Long, k As Long
  FEMIncrementClear
  If lastDof >= 0 Then
    ReDim P3CommittedDisp(lastDof)
    For i = 0 To lastDof
      TDisp(i) = 0#
      UDisp(i) = 0#
      Disp(i) = 0#
      P3CommittedDisp(i) = 0#
    Next i
    ReDim P3LockedSelfWeight(lastDof)
    ReDim P3LockedApplied(lastDof)
    ' Stress history was cleared; accepted internal force must match it.
    ReDim P3FinalInternalForce(lastDof)
    ReDim iNForce(lastDof)
  End If
  P3GravityCommitted = False
  For k = 0 To NumberOfElement - 1
    P3ResetElementHistory k
  Next k
  P3HoldOrphanDofs
  P3AssembleSelfWeightOnly
End Sub

Private Sub P3ResetKinematicState(ByVal moveGeom As Boolean)
  Dim i As Long, j As Long, k As Long, nd As Long
  Dim moved As Element_Data, reason As String
  If moveGeom Then
    ' Validate the proposed straight-T6 reference map before changing any
    ' accepted coordinate or history. Never project midpoint displacements.
    For k = 0 To NumberOfElement - 1
      If FEMElementIsT6(k) Then
        For j = 0 To 7
          nd = Elem(k).node(j)
          moved.x(j) = XXX(2 * nd) + TDisp(2 * nd)
          moved.y(j) = XXX(2 * nd + 1) + TDisp(2 * nd + 1)
        Next j
        If Not FEMT6GeometryValid(moved) Then
          reason = "RESET_STRESS後のT6が直線辺・辺中点条件を満たしません。曲線T6への座標更新は未対応です。受理済み座標と履歴は保持します。要素=" & CStr(k + 1)
          SetAnalysisFailure RESULT_INPUT_ERROR, reason, vbObjectError + 3981, k, -1, CurrentIncrement, CurrentIteration
          Err.Raise vbObjectError + 3981, "FEM.P3ResetKinematicState", reason
        End If
      End If
    Next k
    For k = 0 To NumberOfElement - 1
      For j = 0 To 7
        nd = Elem(k).node(j)
        If nd >= 0 Then
          Elem(k).x(j) = XXX(2 * nd) + TDisp(2 * nd)
          Elem(k).y(j) = XXX(2 * nd + 1) + TDisp(2 * nd + 1)
        End If
      Next j
    Next k
    If lastDof >= 0 Then
      For i = 0 To lastDof
        XXX(i) = XXX(i) + TDisp(i)
      Next i
    End If
    P6InvalidateTangentGeneration
    If Not SetElmMat() Then Err.Raise vbObjectError + 3241, "FEM.P3ResetKinematicState", "RESET_STRESSの剛性再作成に失敗しました。"
    SetTotalMat
  End If
  P3ZeroTrialKinematics
  FEMReferenceReset
  If Not P3SetMaterialForStrengthFactor(1#) Then Err.Raise vbObjectError + 3242, "FEM.P3ResetKinematicState", "強度をFs=1へ戻せませんでした。"
  FSS = 1#
  P3RecountActivePlasticPoints
End Sub

Private Function P3KindIsJoint(ByVal kindText As String) As Boolean
  P3KindIsJoint = (UCase$(Trim$(kindText)) = "JOINT")
End Function

Private Function P3ParseStrictDouble(ByVal rawText As String, ByRef value As Double, ByRef failMessage As String) As Boolean
  Dim t As String
  P3ParseStrictDouble = False
  value = 0#
  t = Trim$(rawText)
  If Len(t) = 0 Then
    failMessage = "数値が空です。"
    Exit Function
  End If
  If Not IsNumeric(t) Then
    failMessage = "数値ではありません。値=" & t
    Exit Function
  End If
  On Error GoTo ParseFail
  value = CDbl(t)
  If Not P2IsFinite(value) Then
    failMessage = "数値が有限ではありません。値=" & t
    Exit Function
  End If
  P3ParseStrictDouble = True
  Exit Function
ParseFail:
  failMessage = "数値の変換に失敗しました。値=" & t
End Function

Public Function P3ValidateJointMaterial(ByRef mat As Material_Data, ByRef failMessage As String) As Boolean
  P3ValidateJointMaterial = False
  If mat.kn <= 0# Then
    failMessage = "ジョイントのKnは正で指定してください。"
    Exit Function
  End If
  If mat.ks <= 0# Then
    failMessage = "ジョイントのKsは正で指定してください。"
    Exit Function
  End If
  If mat.cohesion < 0# Then
    failMessage = "ジョイントの粘着力は0以上で指定してください。"
    Exit Function
  End If
  If mat.fai < 0# Then
    failMessage = "ジョイントの摩擦角は0度以上で指定してください。"
    Exit Function
  End If
  If mat.fai >= 89.999 Then
    failMessage = "ジョイントの摩擦角が90度以上または特異点に近すぎます。"
    Exit Function
  End If
  ' Current JOINT law caps stress from total slip; it has no plastic-slip
  ' memory or dilatancy return mapping. Do not silently accept unused psi.
  If mat.psai <> 0# Then
    failMessage = "現行JOINTは履歴なしの応力上限モデルです。ダイレタンシー角psiは0のみ対応しています。"
    Exit Function
  End If
  If mat.thickness <= 0# Then
    failMessage = "ジョイントの厚さは正で指定してください。"
    Exit Function
  End If
  If mat.weight < 0# Then
    failMessage = "ジョイントの単位体積重量は0以上で指定してください。"
    Exit Function
  End If
  P3ValidateJointMaterial = True
End Function

Public Function P3ValidateSolidMaterial(ByRef mat As Material_Data, ByRef failMessage As String) As Boolean
  P3ValidateSolidMaterial = False
  If Not P2MaterialConstantsAreValid(mat.young, mat.Poisson, mat.fai, mat.cohesion, mat.psai, P2_DEFAULT_TOLERANCE, failMessage) Then Exit Function
  If mat.thickness <= 0# Then
    failMessage = "板厚は正で指定してください。"
    Exit Function
  End If
  If mat.weight < 0# Then
    failMessage = "単位体積重量は0以上で指定してください。"
    Exit Function
  End If
  P3ValidateSolidMaterial = True
End Function

Private Function P3ValidateAssignedMaterial(ByRef mat As Material_Data, ByRef failMessage As String) As Boolean
  If P3KindIsJoint(mat.kind) Then
    P3ValidateAssignedMaterial = P3ValidateJointMaterial(mat, failMessage)
  Else
    P3ValidateAssignedMaterial = P3ValidateSolidMaterial(mat, failMessage)
  End If
End Function

Private Function P3ParseMatSetToken(ByVal rawText As String, ByVal keyName As String, ByRef found As Boolean, ByRef value As Double, ByRef failMessage As String) As Boolean
  Dim parts() As String, i As Long, token As String, p As Long, lhs As String
  found = False
  value = 0#
  P3ParseMatSetToken = True
  If Len(rawText) = 0 Then Exit Function
  parts = Split(rawText, ";")
  For i = LBound(parts) To UBound(parts)
    token = Trim$(parts(i))
    p = InStr(1, token, "=")
    If p > 1 Then
      lhs = LCase$(Trim$(left$(token, p - 1)))
      If lhs = LCase$(keyName) Then
        found = True
        If Not P3ParseStrictDouble(mid$(token, p + 1), value, failMessage) Then
          failMessage = keyName & "=" & failMessage
          P3ParseMatSetToken = False
        End If
        Exit Function
      End If
    End If
  Next i
End Function

Private Function P3ApplyMatSet(ByVal stageIndex As Long) As Boolean
  Dim targetId As Long, sourceId As Long, idx As Long, srcIdx As Long
  Dim paramText As String, found As Boolean, value As Double, piValue As Double
  Dim shearModulus As Double, lameLambda As Double
  Dim matNote As String, failMessage As String
  Dim destIsJoint As Boolean, srcIsJoint As Boolean
  P3ApplyMatSet = False
  matNote = ""
  P3StateNote = ""
  targetId = P3StageMaterialId(stageIndex)
  If targetId < 1 Or targetId > NumberOfMaterial Then
    SetAnalysisFailure RESULT_INPUT_ERROR, "MATSETの材料番号が範囲外です。ステージ=" & CStr(P3StageId(stageIndex)), vbObjectError + 3243, -1, -1, CurrentIncrement, CurrentIteration
    Exit Function
  End If
  idx = targetId - 1
  paramText = Trim$(P3StageParam(stageIndex))
  If Len(paramText) = 0 Then
    SetAnalysisFailure RESULT_INPUT_ERROR, "MATSETのパラメータが空です。コピー元材料番号または c=;phi= を指定してください。", vbObjectError + 3244, -1, -1, CurrentIncrement, CurrentIteration
    Exit Function
  End If
  If IsNumeric(paramText) Then
    If Not P3ParseStrictDouble(paramText, value, failMessage) Then
      SetAnalysisFailure RESULT_INPUT_ERROR, "MATSETのコピー元材料が数値ではありません。 " & failMessage, vbObjectError + 3245, -1, -1, CurrentIncrement, CurrentIteration
      Exit Function
    End If
    If value <> CLng(value) Then
      SetAnalysisFailure RESULT_INPUT_ERROR, "MATSETのコピー元は整数の材料番号で指定してください。値=" & CStr(value), vbObjectError + 3245, -1, -1, CurrentIncrement, CurrentIteration
      Exit Function
    End If
    sourceId = CLng(value)
    If sourceId < 1 Or sourceId > NumberOfMaterial Then
      SetAnalysisFailure RESULT_INPUT_ERROR, "MATSETのコピー元材料が範囲外です。値=" & CStr(sourceId), vbObjectError + 3245, -1, -1, CurrentIncrement, CurrentIteration
      Exit Function
    End If
    srcIdx = sourceId - 1
    destIsJoint = P3KindIsJoint(Material(idx).kind)
    srcIsJoint = P3KindIsJoint(P3SheetMaterial(srcIdx).kind)
    If destIsJoint Xor srcIsJoint Then
      SetAnalysisFailure RESULT_INPUT_ERROR, "MATSETはJOINTと非JOINTを相互にコピーできません。先=" & CStr(targetId) & " 元=" & CStr(sourceId), vbObjectError + 3247, -1, -1, CurrentIncrement, CurrentIteration
      Exit Function
    End If
    Material(idx) = P3SheetMaterial(srcIdx)
  Else
    If Not P3ParseMatSetToken(paramText, "c", found, value, failMessage) Then
      SetAnalysisFailure RESULT_INPUT_ERROR, "MATSET: " & failMessage, vbObjectError + 3248, -1, -1, CurrentIncrement, CurrentIteration
      Exit Function
    End If
    If found Then Material(idx).cohesion = value
    If Not P3ParseMatSetToken(paramText, "phi", found, value, failMessage) Then
      SetAnalysisFailure RESULT_INPUT_ERROR, "MATSET: " & failMessage, vbObjectError + 3248, -1, -1, CurrentIncrement, CurrentIteration
      Exit Function
    End If
    If Not found Then
      If Not P3ParseMatSetToken(paramText, "fai", found, value, failMessage) Then
        SetAnalysisFailure RESULT_INPUT_ERROR, "MATSET: " & failMessage, vbObjectError + 3248, -1, -1, CurrentIncrement, CurrentIteration
        Exit Function
      End If
    End If
    If found Then Material(idx).fai = value
    If Not P3ParseMatSetToken(paramText, "psi", found, value, failMessage) Then
      SetAnalysisFailure RESULT_INPUT_ERROR, "MATSET: " & failMessage, vbObjectError + 3248, -1, -1, CurrentIncrement, CurrentIteration
      Exit Function
    End If
    If Not found Then
      If Not P3ParseMatSetToken(paramText, "psai", found, value, failMessage) Then
        SetAnalysisFailure RESULT_INPUT_ERROR, "MATSET: " & failMessage, vbObjectError + 3248, -1, -1, CurrentIncrement, CurrentIteration
        Exit Function
      End If
    End If
    If found Then Material(idx).psai = value
    If Not P3ParseMatSetToken(paramText, "E", found, value, failMessage) Then
      SetAnalysisFailure RESULT_INPUT_ERROR, "MATSET: " & failMessage, vbObjectError + 3248, -1, -1, CurrentIncrement, CurrentIteration
      Exit Function
    End If
    If Not found Then
      If Not P3ParseMatSetToken(paramText, "young", found, value, failMessage) Then
        SetAnalysisFailure RESULT_INPUT_ERROR, "MATSET: " & failMessage, vbObjectError + 3248, -1, -1, CurrentIncrement, CurrentIteration
        Exit Function
      End If
    End If
    If found Then
      If P3KindIsJoint(Material(idx).kind) Then
        matNote = "JOINTにE=は無視。kn=を使ってください。"
      Else
        Material(idx).young = value
      End If
    End If
    If Not P3ParseMatSetToken(paramText, "nu", found, value, failMessage) Then
      SetAnalysisFailure RESULT_INPUT_ERROR, "MATSET: " & failMessage, vbObjectError + 3248, -1, -1, CurrentIncrement, CurrentIteration
      Exit Function
    End If
    If Not found Then
      If Not P3ParseMatSetToken(paramText, "poisson", found, value, failMessage) Then
        SetAnalysisFailure RESULT_INPUT_ERROR, "MATSET: " & failMessage, vbObjectError + 3248, -1, -1, CurrentIncrement, CurrentIteration
        Exit Function
      End If
    End If
    If found Then Material(idx).Poisson = value
    If Not P3ParseMatSetToken(paramText, "gamma", found, value, failMessage) Then
      SetAnalysisFailure RESULT_INPUT_ERROR, "MATSET: " & failMessage, vbObjectError + 3248, -1, -1, CurrentIncrement, CurrentIteration
      Exit Function
    End If
    If Not found Then
      If Not P3ParseMatSetToken(paramText, "weight", found, value, failMessage) Then
        SetAnalysisFailure RESULT_INPUT_ERROR, "MATSET: " & failMessage, vbObjectError + 3248, -1, -1, CurrentIncrement, CurrentIteration
        Exit Function
      End If
    End If
    If found Then Material(idx).weight = value
    If Not P3ParseMatSetToken(paramText, "ks", found, value, failMessage) Then
      SetAnalysisFailure RESULT_INPUT_ERROR, "MATSET: " & failMessage, vbObjectError + 3248, -1, -1, CurrentIncrement, CurrentIteration
      Exit Function
    End If
    If found Then Material(idx).ks = value
    If Not P3ParseMatSetToken(paramText, "kn", found, value, failMessage) Then
      SetAnalysisFailure RESULT_INPUT_ERROR, "MATSET: " & failMessage, vbObjectError + 3248, -1, -1, CurrentIncrement, CurrentIteration
      Exit Function
    End If
    If found Then
      If P3KindIsJoint(Material(idx).kind) Then
        Material(idx).kn = value
      Else
        matNote = "固体にkn=は無視。E=を使ってください。"
      End If
    End If
  End If
  If P3KindIsJoint(Material(idx).kind) Then
    If Material(idx).ks <= 0# Then Material(idx).ks = 0.1 * Material(idx).kn
  End If
  If Not P3ValidateAssignedMaterial(Material(idx), failMessage) Then
    SetAnalysisFailure RESULT_INPUT_ERROR, "MATSETの材料定数が範囲外です。材料=" & CStr(targetId) & " " & failMessage, vbObjectError + 3249, -1, -1, CurrentIncrement, CurrentIteration
    Exit Function
  End If
  piValue = 3.14159265358979
  If P3KindIsJoint(Material(idx).kind) Then
    Material(idx).ElasticD00 = Material(idx).kn
    Material(idx).ElasticD01 = 0#
    Material(idx).ElasticD22 = Material(idx).ks
  Else
    shearModulus = Material(idx).young / (2# * (1# + Material(idx).Poisson))
    lameLambda = Material(idx).young * Material(idx).Poisson / ((1# + Material(idx).Poisson) * (1# - 2# * Material(idx).Poisson))
    Material(idx).ElasticD00 = lameLambda + 2# * shearModulus
    Material(idx).ElasticD01 = lameLambda
    Material(idx).ElasticD22 = shearModulus
  End If
  Material(idx).SinFriction = Sin(Material(idx).fai * piValue / 180#)
  Material(idx).CosFriction = Cos(Material(idx).fai * piValue / 180#)
  Material(idx).SinDilation = Sin(Material(idx).psai * piValue / 180#)
  Material(idx).CosDilation = Cos(Material(idx).psai * piValue / 180#)
  Material(idx).MaterialCacheReady = True
  P3OriginalMaterial(idx) = Material(idx)
  P6InvalidateTangentGeneration
  If Not SetElmMat() Then
    SetAnalysisFailure RESULT_MATERIAL_ERROR, "MATSET後の剛性再作成に失敗しました。", vbObjectError + 3246, -1, -1, CurrentIncrement, CurrentIteration
    Exit Function
  End If
  SetTotalMat
  P3AssembleSelfWeightOnly
  P3RecountActivePlasticPoints
  If Len(matNote) > 0 Then P3StateNote = matNote
  P3ApplyMatSet = True
End Function

Public Sub P3JointBuild(ByVal elementId As Long)
  P3JointEval elementId, False
End Sub

Public Sub P3JointEval(ByVal elementId As Long, ByVal addForce As Boolean)
  Dim a As Long, i As Long, j As Long, gp As Long, materialIndex As Long
  Dim knValue As Double, ksValue As Double, jac As Double, dVolume As Double
  Dim dXdxi As Double, dYdxi As Double, tx As Double, ty As Double, nxVal As Double, nyVal As Double
  Dim gapValue As Double, slipValue As Double, fnValue As Double, fsValue As Double
  Dim tauMax As Double, dnn As Double, dss As Double, dsn As Double, scaleValue As Double
  Dim plasticSlip As Double
  Dim umx As Double, umy As Double, usx As Double, usy As Double
  Dim xiValue As Double, n0 As Double, n1 As Double, n2 As Double
  Dim dn0 As Double, dn1 As Double, dn2 As Double
  Dim shapeN(0 To 2) As Double, dN(0 To 2) As Double
  Dim bn(0 To 11) As Double, bs(0 To 11) As Double
  Dim xiG(0 To 2) As Double, wG(0 To 2) As Double
  Dim dofId As Long, piValue As Double, tanPhi As Double
  If elementId < 0 Or elementId > NumberOfElement - 1 Then Exit Sub
  materialIndex = Elem(elementId).MatNo
  If materialIndex < 0 Or materialIndex > NumberOfMaterial - 1 Then Exit Sub
  Elem(elementId).IsJoint = True
  For i = 0 To 5
    If Elem(elementId).node(i) < 0 Then Exit Sub
    Elem(elementId).elnode(2 * i) = 2 * Elem(elementId).node(i)
    Elem(elementId).elnode(2 * i + 1) = 2 * Elem(elementId).node(i) + 1
  Next i
  For i = 12 To 15
    Elem(elementId).elnode(i) = -1
  Next i
  For i = 0 To 15
    For j = 0 To 15
      Elem(elementId).kmat(i, j) = 0#
    Next j
  Next i
  Elem(elementId).ElmWeight = 0#
  Elem(elementId).HourglassModeCount = 0
  Elem(elementId).HourglassScale = 0#
  knValue = Material(materialIndex).kn
  If knValue <= 0# Then knValue = Material(materialIndex).young
  ksValue = Material(materialIndex).ks
  If ksValue <= 0# Then ksValue = 0.1 * knValue
  piValue = 3.14159265358979
  tanPhi = Tan(Material(materialIndex).fai * piValue / 180#)
  xiG(0) = -0.774596669241483: xiG(1) = 0#: xiG(2) = 0.774596669241483
  wG(0) = 0.555555555555556: wG(1) = 0.888888888888889: wG(2) = 0.555555555555556
  For gp = 0 To 2
    xiValue = xiG(gp)
    shapeN(0) = 0.5 * xiValue * (xiValue - 1#)
    shapeN(1) = 0.5 * xiValue * (xiValue + 1#)
    shapeN(2) = 1# - xiValue * xiValue
    dN(0) = xiValue - 0.5
    dN(1) = xiValue + 0.5
    dN(2) = -2# * xiValue
    dXdxi = 0#: dYdxi = 0#
    For a = 0 To 2
      dXdxi = dXdxi + dN(a) * Elem(elementId).x(a)
      dYdxi = dYdxi + dN(a) * Elem(elementId).y(a)
    Next a
    jac = Sqr(dXdxi * dXdxi + dYdxi * dYdxi)
    If jac < 0.000000000001 Then
      Elem(elementId).dj(gp) = 0#
      Elem(elementId).JointContact(gp) = 1
      GoTo NextJointGp
    End If
    tx = dXdxi / jac
    ty = dYdxi / jac
    nxVal = ty
    nyVal = -tx
    gapValue = 0#: slipValue = 0#
    For a = 0 To 2
      umx = TDisp(Elem(elementId).elnode(2 * a))
      umy = TDisp(Elem(elementId).elnode(2 * a + 1))
      usx = TDisp(Elem(elementId).elnode(6 + 2 * a))
      usy = TDisp(Elem(elementId).elnode(7 + 2 * a))
      gapValue = gapValue + shapeN(a) * ((usx - umx) * nxVal + (usy - umy) * nyVal)
      slipValue = slipValue + shapeN(a) * ((usx - umx) * tx + (usy - umy) * ty)
    Next a
    For i = 0 To 11
      bn(i) = 0#: bs(i) = 0#
    Next i
    For a = 0 To 2
      bn(2 * a) = -shapeN(a) * nxVal
      bn(2 * a + 1) = -shapeN(a) * nyVal
      bs(2 * a) = -shapeN(a) * tx
      bs(2 * a + 1) = -shapeN(a) * ty
      bn(6 + 2 * a) = shapeN(a) * nxVal
      bn(6 + 2 * a + 1) = shapeN(a) * nyVal
      bs(6 + 2 * a) = shapeN(a) * tx
      bs(6 + 2 * a + 1) = shapeN(a) * ty
    Next a
    dnn = knValue
    dss = ksValue: dsn = 0#
    fnValue = knValue * gapValue
    plasticSlip = 0#
    If FEMJointHistoryActive Then plasticSlip = Elem(elementId).mStmat(12, gp)
    fsValue = ksValue * (slipValue - plasticSlip)
    ' gap>0 はマスター外向き法線に対する開口（引張）。AllowTension=False なら剥離。
    ' fn=kn*gap なので圧縮は fn<0。ここを引張側と取り違えると接合が常にゼロ剛性になる。
    If (Not Material(materialIndex).AllowTension) And (gapValue > 0.000000000001) Then
      dnn = 0#: dss = 0#: fnValue = 0#: fsValue = 0#
      Elem(elementId).JointContact(gp) = 1
    Else
      tauMax = Material(materialIndex).cohesion
      If fnValue < 0# Then tauMax = tauMax + (-fnValue) * tanPhi
      If tauMax < 0# Then tauMax = 0#
      If Abs(fsValue) > tauMax Then
        If fsValue >= 0# Then fsValue = tauMax Else fsValue = -tauMax
        dss = 0#
        If FEMJointHistoryActive Then plasticSlip = slipValue - fsValue / ksValue
        ' Derivative of the SAME Coulomb cap; normal traction is independent of slip (psi=0).
        If fnValue < 0# And (P3FlowPolicyIsInconsistent() Or GWActive) Then dsn = -Sgn(fsValue) * knValue * tanPhi
        Elem(elementId).JointContact(gp) = 2
      Else
        Elem(elementId).JointContact(gp) = 0
      End If
    End If
    dVolume = wG(gp) * jac * Material(materialIndex).thickness
    If dVolume < 0# Then dVolume = -dVolume
    Elem(elementId).dj(gp) = dVolume
    Elem(elementId).Stmat(0, gp) = -fnValue
    If GWActive Then Elem(elementId).Stmat(16, gp) = -fnValue + GWJointPressure(elementId, gp)
    Elem(elementId).Stmat(1, gp) = fsValue
    Elem(elementId).Stmat(2, gp) = gapValue
    Elem(elementId).Stmat(10, gp) = slipValue
    If FEMJointHistoryActive Then Elem(elementId).Stmat(12, gp) = plasticSlip
    For i = 0 To 11
      For j = 0 To 11
        Elem(elementId).kmat(i, j) = Elem(elementId).kmat(i, j) + dVolume * (dnn * bn(i) * bn(j) + dss * bs(i) * bs(j) + dsn * bs(i) * bn(j))
      Next j
    Next i
    If addForce Then
      For i = 0 To 11
        dofId = Elem(elementId).elnode(i)
        If dofId >= 0 And dofId <= lastDof Then
          iNForce(dofId) = iNForce(dofId) + dVolume * (fnValue * bn(i) + fsValue * bs(i))
        End If
      Next i
    End If
NextJointGp:
  Next gp
  P3ClearElemElasticKmat elementId
End Sub

Private Sub P3ClearTransientFailure()
  AnalysisOK = False
  ResultStatus = RESULT_NOT_RUN
  AnalysisMessage = vbNullString
  AnalysisErrorNumber = 0
  FailureElement = -1
  FailureGaussPoint = -1
  FailureIncrement = -1
  FailureIteration = -1
  ResultRevision = 0
  P3CurrentElementZeroIncrement = False
End Sub

Public Sub P3ResetFailureDiagnostics()
  P3FailureKind = "NONE": P3FailureLambda = 0#: P3FailureResidual = 0#
  P3FailureLinearResidual = 0#: P3FailureCorrection = 0#: P3FailurePlasticPoints = 0: P3FailureMaxDisp = 0#
End Sub

Private Sub P3RecordRejectedAttempt(ByVal lambdaTarget As Double, ByVal correctionRatio As Double)
  Dim i As Long, rawReason As String, triggerReason As String
  rawReason = P3AccelFailureReason()
  triggerReason = rawReason
  ' A recovery can exhaust the SAME global iteration budget after a band
  ' direction failed. Its explicit terminal status/code takes precedence
  ' over that earlier trigger. Code3207 is emitted only at an exhausted
  ' budget; early GLOBAL/ELASTIC_STAGNATION keeps its legacy code3202.
  ' Genuine linear/material errors are retained.
  If ResultStatus = RESULT_NONCONVERGED And AnalysisErrorNumber = vbObjectError + 3207 Then rawReason = "GLOBAL_ITERATION_LIMIT"
  If InStr(rawReason, "SOLVE_FAILURE") > 0 Then
    P3FailureKind = "LINEAR_SOLVER"
  ElseIf InStr(rawReason, "TANGENT_BUILD") > 0 Then
    P3FailureKind = "TANGENT_BUILD"
  ElseIf InStr(rawReason, "TRIAL_STATE") > 0 Or InStr(rawReason, "MATERIAL") > 0 Or InStr(rawReason, "NO_VALID_STATE") > 0 Or InStr(rawReason, "BEST_STATE_REJECT") > 0 Then
    P3FailureKind = "CONSTITUTIVE_UPDATE"
  ElseIf InStr(rawReason, "GLOBAL_ITERATION_LIMIT") > 0 Then
    P3FailureKind = "GLOBAL_ITERATION_LIMIT"
  ElseIf InStr(rawReason, "LINESEARCH") > 0 Then
    P3FailureKind = "LINE_SEARCH"
  Else
    P3FailureKind = "UNKNOWN"
  End If
  If InStr(1, rawReason, "STAGNATION", vbTextCompare) > 0 Then P3FailureKind = "GLOBAL_STAGNATION"
  P3FailureLambda = lambdaTarget: P3FailureResidual = RelativeResidualFree
  P3FailureCorrection = correctionRatio: P3FailureLinearResidual = P6IterativeLastResidual
  P3FailurePlasticPoints = P3ActivePlasticPointCount
  P3FailureMaxDisp = 0#
  For i = 0 To lastDof
    If Abs(TDisp(i)) > P3FailureMaxDisp Then P3FailureMaxDisp = Abs(TDisp(i))
  Next i
  P6SolverEvent "REJECTED_ATTEMPT", "class=" & P3FailureKind & ";reason=" & rawReason & ";trigger_reason=" & triggerReason & _
    ";lambda_target=" & Format$(lambdaTarget, "0.000000000000") & ";relres=" & Format$(P3FailureResidual, "0.000E+00") & _
    ";linear_relres=" & Format$(P3FailureLinearResidual, "0.000E+00") & ";correction=" & Format$(correctionRatio, "0.000E+00") & _
    ";plastic_points=" & CStr(P3FailurePlasticPoints) & ";umax=" & Format$(P3FailureMaxDisp, "0.000E+00")
End Sub

Public Function P3SrmFailureClass(Optional ByVal shortened As Boolean = False) As String
  If ResultStatus = RESULT_NONCONVERGED And AnalysisErrorNumber = vbObjectError + 3288 And P3FailureKind = "ACCEPTED_PROGRESS_STALL" Then
    P3SrmFailureClass = "LOW_LOAD_PROGRESS"
    Exit Function
  End If
  ' A solver/material/capacity failure is not evidence of a physical SRM limit.
  If ResultStatus = RESULT_NONCONVERGED And AnalysisErrorNumber <> 18 And _
     P2IsFinite(P3FailureResidual) And P2IsFinite(P3FailureLinearResidual) And _
     (P3FailureKind = "GLOBAL_ITERATION_LIMIT" Or P3FailureKind = "LINE_SEARCH") And _
     P3FailurePlasticPoints > 0 Then
    If shortened Then
      P3SrmFailureClass = "PROBE_NONCONVERGED"
    Else
      P3SrmFailureClass = "NONCONVERGENCE_BOUNDARY"
    End If
  Else
    P3SrmFailureClass = "NUMERICAL_FAILURE"
  End If
End Function

Private Function P3SrmWidthReached(ByVal lower As Double, ByVal upper As Double, ByVal target As Double) As Boolean
  Dim scaleValue As Double
  scaleValue = Abs(lower) + Abs(upper) + Abs(target): If scaleValue < 1# Then scaleValue = 1#
  P3SrmWidthReached = ((upper - lower) <= target + 0.000000000001 * scaleValue)
End Function

Private Function P3IsFatalFailure() As Boolean
  If P3UserCancel Then
    P3IsFatalFailure = True
    Exit Function
  End If
  If P3SearchFatal Then
    P3IsFatalFailure = True
    Exit Function
  End If
  If AnalysisErrorNumber = 18 Then
    P3IsFatalFailure = True
    Exit Function
  End If
  If ResultStatus = RESULT_INPUT_ERROR Or ResultStatus = RESULT_CAPACITY_ERROR Or ResultStatus = RESULT_RUNTIME_ERROR Or ResultStatus = RESULT_GLOBAL_SINGULAR Then
    P3IsFatalFailure = True
    Exit Function
  End If
  If ResultStatus = RESULT_MATERIAL_ERROR Then
    P3IsFatalFailure = True
  End If
End Function

Private Function P3HasLaterEnabledSrm(ByVal afterIndex As Long) As Boolean
  Dim i As Long
  P3HasLaterEnabledSrm = False
  For i = afterIndex + 1 To P3StageN
    If P3StageOn(i) Then
      If P3StageKind(i) = "SRM" Then
        P3HasLaterEnabledSrm = True
        Exit Function
      End If
    End If
  Next i
End Function

Private Function P3CanDeferGravityToSrm(ByVal stageIndex As Long) As Boolean
  P3CanDeferGravityToSrm = False
  If P3ReplayQuiet Then Exit Function
  If P3SrmTrialRunning Then Exit Function
  If P3UserCancel Or P3SearchFatal Then Exit Function
  If AnalysisErrorNumber = 18 Then Exit Function
  If P3SrmFailureClass() <> "NONCONVERGENCE_BOUNDARY" Then Exit Function
  If Not P3HasLaterEnabledSrm(stageIndex) Then Exit Function
  P3CanDeferGravityToSrm = True
End Function

Private Sub P3TraceIteration(ByVal eventName As String)
  If femIoMode = "ITER" Then FEMIoLog eventName, "ITER", "giter=" & CStr(P3GlobalIterationCount)
End Sub

Private Sub P3NoteSolveAge()
  If P3TangentJustRebuilt Then
    P3TangentAge = 0
    P3TangentJustRebuilt = False
    P6TanSolve0 = P6TanSolve0 + 1
  Else
    P3TangentAge = P3TangentAge + 1
    If P3TangentAge = 1 Then
      P6TanSolve1 = P6TanSolve1 + 1
    ElseIf P3TangentAge = 2 Then
      P6TanSolve2 = P6TanSolve2 + 1
    Else
      P6TanSolve3 = P6TanSolve3 + 1
    End If
  End If
End Sub

Private Sub P3PerfTrace(ByVal eventName As String, ByVal stepSize As Double, ByVal consecutiveCutback As Long, ByVal duMax As Double, ByVal lambdaNow As Double, ByVal lambdaTarget As Double)
  Dim stageNo As Long
  Dim kindText As String
  ' During an SRM trial the inner replay is GRAVITY/APPLY. Log the outer SRM stage.
  If P3SrmTrialRunning And P3SrmLogStageNo > 0 Then
    stageNo = P3SrmLogStageNo
    kindText = P3SrmLogKind
    If Len(kindText) = 0 Then kindText = "SRM"
  Else
    stageNo = P3RunLogStageNo
    kindText = P3RunLogKind
  End If
  P6PerfTrace eventName, stepSize, consecutiveCutback, duMax, lambdaNow, lambdaTarget, stageNo, kindText
  If eventName = "CUTBACK" Then P6SolverEvent "CUTBACK", "step=" & Format$(stepSize, "0.000E+00")
End Sub

Private Sub P3CaptureOriginalMaterial()
  Dim i As Long
  ReDim P3OriginalMaterial(NumberOfMaterial - 1)
  ReDim P3SheetMaterial(NumberOfMaterial - 1)
  For i = 0 To NumberOfMaterial - 1
    P3SheetMaterial(i) = Material(i)
    P3OriginalMaterial(i) = Material(i)
  Next i
End Sub

Public Function P3SetMaterialForStrengthFactor(ByVal strengthFactor As Double) As Boolean
  Dim i As Long, piValue As Double
  Dim phiDeg As Double, psiDeg As Double, origPhi As Double, origPsi As Double
  Dim constFail As String
  P3SetMaterialForStrengthFactor = False
  If strengthFactor <= 0# Then
    SetAnalysisFailure RESULT_INPUT_ERROR, "P3の強度低減係数は正で指定してください。", vbObjectError + 3210, -1, -1, CurrentIncrement, CurrentIteration
    Exit Function
  End If
  piValue = 3.14159265358979
  P3EnsurePolicyCache
  For i = 0 To NumberOfMaterial - 1
    Material(i).young = P3OriginalMaterial(i).young
    Material(i).Poisson = P3OriginalMaterial(i).Poisson
    Material(i).thickness = P3OriginalMaterial(i).thickness
    Material(i).weight = P3OriginalMaterial(i).weight
    Material(i).kind = P3OriginalMaterial(i).kind
    Material(i).kn = P3OriginalMaterial(i).kn
    Material(i).ks = P3OriginalMaterial(i).ks
    Material(i).AllowTension = P3OriginalMaterial(i).AllowTension
    Material(i).ElasticD00 = P3OriginalMaterial(i).ElasticD00
    Material(i).ElasticD01 = P3OriginalMaterial(i).ElasticD01
    Material(i).ElasticD22 = P3OriginalMaterial(i).ElasticD22
    origPhi = P3OriginalMaterial(i).fai
    origPsi = P3OriginalMaterial(i).psai
    If Not P3OriginalMaterial(i).ReduceStrength Or FEMDeformationMode() Then
      phiDeg = origPhi
      psiDeg = origPsi
      Material(i).cohesion = P3OriginalMaterial(i).cohesion
    Else
      phiDeg = Atn(Tan(origPhi * piValue / 180#) / strengthFactor) * 180# / piValue
      If P3SrmPsiMode = 1 Then
        psiDeg = Atn(Tan(origPsi * piValue / 180#) / strengthFactor) * 180# / piValue
      Else
        psiDeg = origPsi
      End If
      ' Apply the selected dilation policy before the Davis equivalent.
      If P3SrmPsiMode <> 2 Then
        If psiDeg > phiDeg Then psiDeg = phiDeg
      End If
      Material(i).cohesion = P3OriginalMaterial(i).cohesion / strengthFactor
    End If
    ' Davis equivalent c*,phi* is for continuum MC only. JOINT keeps its own Coulomb c,phi.
    If P3FlowPolicyIsDavis() And (Not P3KindIsJoint(Material(i).kind)) Then P3ApplyDavisEquivalent phiDeg, psiDeg, Material(i).cohesion
    Material(i).fai = phiDeg
    Material(i).psai = psiDeg
    Material(i).ReduceStrength = P3OriginalMaterial(i).ReduceStrength
    Material(i).InitialActive = P3OriginalMaterial(i).InitialActive
    Material(i).SinFriction = Sin(Material(i).fai * piValue / 180#)
    Material(i).CosFriction = Cos(Material(i).fai * piValue / 180#)
    Material(i).SinDilation = Sin(Material(i).psai * piValue / 180#)
    Material(i).CosDilation = Cos(Material(i).psai * piValue / 180#)
    If Material(i).kind = "JOINT" Then
      Material(i).ElasticD00 = Material(i).kn
      Material(i).ElasticD01 = 0#
      Material(i).ElasticD22 = Material(i).ks
    End If
    Material(i).MaterialCacheReady = True
    If Material(i).kind <> "JOINT" Then
      If Not P2MaterialConstantsAreValid(Material(i).young, Material(i).Poisson, Material(i).fai, Material(i).cohesion, Material(i).psai, P2_DEFAULT_TOLERANCE, constFail) Then
        SetAnalysisFailure RESULT_INPUT_ERROR, "強度低減後の材料定数が範囲外です。材料=" & CStr(i + 1), vbObjectError + 3210, -1, -1, CurrentIncrement, CurrentIteration
        Exit Function
      End If
    End If
   Next i
   If Abs(strengthFactor - P3CurrentStrengthFactor) > 0.000000000001 Then
     P6InvalidateStrengthGeneration
     P3InvalidateElasticKmatCache
   End If
   P3CurrentStrengthFactor = strengthFactor
   P3SetMaterialForStrengthFactor = True
End Function

' Shared by the solver and the completed-SRM checkpoint request.
Public Function P3EffectiveSrmPsiPolicy() As String
  Select Case UCase$(Trim$(P6ReadTextSetting("SRM_PSI_POLICY", "CAP")))
    Case "REDUCE": P3EffectiveSrmPsiPolicy = "REDUCE"
    Case "KEEP": P3EffectiveSrmPsiPolicy = "KEEP"
    Case Else: P3EffectiveSrmPsiPolicy = "CAP"
  End Select
End Function

Public Function P3EffectiveSrmFmax() As Double
  Dim upper As Double
  upper = P6ReadSetting("SRM_FMAX", 3#)
  If upper <= 1# Then upper = 3#
  P3EffectiveSrmFmax = upper
End Function

Public Function P3EffectiveSrmTolerance() As Double
  Dim width As Double
  width = P6ReadSetting("SRM_TOL", 0.025)
  If width < 0.001 Then width = 0.001
  P3EffectiveSrmTolerance = width
End Function

Public Sub P3EnsurePolicyCache()
  Dim flowText As String, psiText As String, weightText As String
  If P3PolicyCacheReady Then Exit Sub
  flowText = UCase$(Trim$(P6ReadTextSetting("FLOW_POLICY", "INCONSISTENT")))
  If flowText = "DAVIS" Then
    P3FlowPolicyMode = 1
  Else
    P3FlowPolicyMode = 0
  End If
  psiText = P3EffectiveSrmPsiPolicy()
  If psiText = "REDUCE" Then
    P3SrmPsiMode = 1
  ElseIf psiText = "KEEP" Then
    P3SrmPsiMode = 2
  Else
    P3SrmPsiMode = 0
  End If
  weightText = UCase$(Trim$(P6ReadTextSetting("WEIGHT_MODE", "TOTAL")))
  If weightText = "TOTAL" Then
    P3WeightMode = 0
  Else
    P3WeightMode = -1
  End If
  P3PolicyCacheReady = True
End Sub

Public Function P3FlowPolicyText() As String
  P3EnsurePolicyCache
  If P3FlowPolicyMode = 1 Then
    P3FlowPolicyText = "DAVIS"
  Else
    P3FlowPolicyText = "INCONSISTENT"
  End If
End Function

Private Function P3FlowPolicyIsDavis() As Boolean
  P3EnsurePolicyCache
  P3FlowPolicyIsDavis = (P3FlowPolicyMode = 1)
End Function

Public Function P3FlowPolicyIsInconsistent() As Boolean
  P3EnsurePolicyCache
  P3FlowPolicyIsInconsistent = (P3FlowPolicyMode <> 1)
End Function

Private Sub P3ApplyDavisEquivalent(ByRef phiDeg As Double, ByRef psiDeg As Double, ByRef cohesion As Double)
  Dim piValue As Double, phiRad As Double, psiRad As Double
  Dim denom As Double, ratio As Double, tanPhi As Double
  If Abs(phiDeg - psiDeg) <= 0.000000000001 Then Exit Sub
  piValue = 3.14159265358979
  phiRad = phiDeg * piValue / 180#
  psiRad = psiDeg * piValue / 180#
  denom = 1# - Sin(phiRad) * Sin(psiRad)
  If denom <= 0.000000000001 Then
    psiDeg = phiDeg
    Exit Sub
  End If
  ratio = Cos(psiRad) * Cos(phiRad) / denom
  If ratio < 0# Then ratio = 0#
  cohesion = cohesion * ratio
  tanPhi = Tan(phiRad)
  phiDeg = Atn(tanPhi * ratio) * 180# / piValue
  psiDeg = phiDeg
End Sub


Public Sub P3EnsureElementCounterClockwise(ByRef elementData As Element_Data)
  Dim areaValue As Double
  Dim swapNode As Long, swapX As Double, swapY As Double
  areaValue = (elementData.x(0) * elementData.y(1) - elementData.x(1) * elementData.y(0)) _
            + (elementData.x(1) * elementData.y(2) - elementData.x(2) * elementData.y(1)) _
            + (elementData.x(2) * elementData.y(3) - elementData.x(3) * elementData.y(2)) _
            + (elementData.x(3) * elementData.y(0) - elementData.x(0) * elementData.y(3))
  If areaValue >= 0# Then Exit Sub
  swapNode = elementData.node(1): elementData.node(1) = elementData.node(3): elementData.node(3) = swapNode
  swapX = elementData.x(1): elementData.x(1) = elementData.x(3): elementData.x(3) = swapX
  swapY = elementData.y(1): elementData.y(1) = elementData.y(3): elementData.y(3) = swapY
  swapNode = elementData.node(4): elementData.node(4) = elementData.node(7): elementData.node(7) = swapNode
  swapX = elementData.x(4): elementData.x(4) = elementData.x(7): elementData.x(7) = swapX
  swapY = elementData.y(4): elementData.y(4) = elementData.y(7): elementData.y(7) = swapY
  swapNode = elementData.node(5): elementData.node(5) = elementData.node(6): elementData.node(6) = swapNode
  swapX = elementData.x(5): elementData.x(5) = elementData.x(6): elementData.x(6) = swapX
  swapY = elementData.y(5): elementData.y(5) = elementData.y(6): elementData.y(6) = swapY
End Sub

Public Function P3IsElementActive(ByVal elementId As Long) As Boolean
  If Not P3ElementActiveReady Then
    P3IsElementActive = True
    Exit Function
  End If
  If elementId < LBound(P3ElementActive) Or elementId > UBound(P3ElementActive) Then
    P3IsElementActive = True
    Exit Function
  End If
  P3IsElementActive = P3ElementActive(elementId) And GJParticipates(elementId)
End Function

Public Sub P3InitElementActive()
  Dim i As Long, materialIndex As Long
  If NumberOfElement <= 0 Then
    P3ElementActiveReady = False
    Exit Sub
  End If
  ReDim P3ElementActive(0 To NumberOfElement - 1)
  For i = 0 To NumberOfElement - 1
    materialIndex = Elem(i).MatNo
    If materialIndex >= 0 And materialIndex <= UBound(Material) Then
      P3ElementActive(i) = Material(materialIndex).InitialActive
    Else
      P3ElementActive(i) = True
    End If
  Next i
  P3ElementActiveReady = True
  P3ActiveSetGen = P3ActiveSetGen + 1
  If P3ActiveSetGen <= 0 Then P3ActiveSetGen = 1
  P3LoadIndexReady = False
  P6ScatterReady = False
End Sub

' Live BIRTH zeros history. Resume skip must pass resetHistoryOnBirth:=False so gauss.csv is kept.
Private Sub P3SetMaterialElementsActive(ByVal materialId As Long, ByVal isActive As Boolean, Optional ByVal resetHistoryOnBirth As Boolean = True)
  Dim i As Long
  If materialId <= 0 Or NumberOfElement <= 0 Then Exit Sub
  If Not P3ElementActiveReady Then P3InitElementActive
  For i = 0 To NumberOfElement - 1
    If Elem(i).MatNo = materialId - 1 Then
      If isActive And Not P3ElementActive(i) Then
        If resetHistoryOnBirth Then P3ResetElementHistory i
      End If
      P3ElementActive(i) = isActive
    End If
  Next i
  P3RecountActivePlasticPoints
End Sub

Private Sub P3ResetElementHistory(ByVal elementId As Long)
  Dim i As Long, j As Long, im As Long
  If elementId < 0 Or elementId > NumberOfElement - 1 Then Exit Sub
  GWResetElement elementId
  For im = 0 To 3
    For i = 0 To 16
      Elem(elementId).Stmat(i, im) = 0#
      Elem(elementId).mStmat(i, im) = 0#
    Next i
    For i = 0 To 3
      Elem(elementId).P2PlasticStrain(i, im) = 0#
      P3CommittedPlasticStrain(i, im, elementId) = 0#
    Next i
    Elem(elementId).P2PlasticMultiplier(im) = 0#
    Elem(elementId).P2YieldFunction(im) = 0#
    Elem(elementId).P2Yielded(im) = False
    Elem(elementId).P2LastSuccessfulSubsteps(im) = 1
    Elem(elementId).P2EasySubstepStreak(im) = 0
    P3CommittedPlasticMultiplier(im, elementId) = 0#
    P3CommittedYieldFunction(im, elementId) = 0#
    P3CommittedYielded(im, elementId) = False
    For j = 0 To 2
      Elem(elementId).P2PrincipalStress(j, im) = 0#
      P3CommittedPrincipalStress(j, im, elementId) = 0#
    Next j
  Next im
  P3ResetElementElasticTangent elementId
  On Error Resume Next
  If UBound(P3CommittedSpmatValid, 2) >= elementId Then
    For im = 0 To 3
      P3CommittedSpmatValid(im, elementId) = Elem(elementId).SpmatValid(im)
      For i = 0 To 2
        For j = 0 To 15
          P3CommittedSpmat(i, j, im, elementId) = Elem(elementId).Spmat(i, j, im)
        Next j
        For j = 0 To 2
          P3CommittedDpmat(i, j, im, elementId) = Elem(elementId).Dpmat(i, j, im)
        Next j
      Next i
    Next im
  End If
  Err.Clear
  PlasticLogResetElement elementId
End Sub

Private Sub P3EnsureMaterialElasticCache(ByVal materialIndex As Long)
  Dim shearModulus As Double, lameLambda As Double
  If materialIndex < 0 Or materialIndex > NumberOfMaterial - 1 Then Exit Sub
  If Material(materialIndex).MaterialCacheReady Then Exit Sub
  If Material(materialIndex).kind = "JOINT" Then
    Material(materialIndex).ElasticD00 = Material(materialIndex).kn
    Material(materialIndex).ElasticD01 = 0#
    Material(materialIndex).ElasticD22 = Material(materialIndex).ks
    Material(materialIndex).MaterialCacheReady = True
    Exit Sub
  End If
  shearModulus = Material(materialIndex).young / (2# * (1# + Material(materialIndex).Poisson))
  lameLambda = Material(materialIndex).young * Material(materialIndex).Poisson / ((1# + Material(materialIndex).Poisson) * (1# - 2# * Material(materialIndex).Poisson))
  Material(materialIndex).ElasticD00 = lameLambda + 2# * shearModulus
  Material(materialIndex).ElasticD01 = lameLambda
  Material(materialIndex).ElasticD22 = shearModulus
  Material(materialIndex).MaterialCacheReady = True
End Sub

Private Sub P3ResetElementElasticTangent(ByVal elementId As Long)
  Dim i As Long, j As Long, im As Long, materialIndex As Long
  If elementId < 0 Or elementId > NumberOfElement - 1 Then Exit Sub
  If Elem(elementId).IsJoint Then
    P3JointBuild elementId
    Exit Sub
  End If
  materialIndex = Elem(elementId).MatNo
  If materialIndex < 0 Or materialIndex > NumberOfMaterial - 1 Then Exit Sub
  P3EnsureMaterialElasticCache materialIndex
  If mElasticKmatReady And mElasticKmatHgGen = P6HgShapeGeneration And Not FEMGroundActive _
     And UBound(mElemKmatElasticGen) >= elementId Then
    If mElemKmatElasticGen(elementId) = mElasticKmatGen And mElemKmatElasticHg(elementId) = 2 _
       And Abs(Elem(elementId).Dmat(0, 0) - Material(materialIndex).ElasticD00) <= 0# _
       And Abs(Elem(elementId).Dmat(0, 1) - Material(materialIndex).ElasticD01) <= 0# _
       And Abs(Elem(elementId).Dmat(2, 2) - Material(materialIndex).ElasticD22) <= 0# Then
      For im = 0 To 3
        For i = 0 To 2
          For j = 0 To 2: Elem(elementId).Dpmat(i, j, im) = Elem(elementId).Dmat(i, j): Next j
          For j = 0 To 15: Elem(elementId).Spmat(i, j, im) = Elem(elementId).Smat(i, j, im): Next j
        Next i
        Elem(elementId).SpmatValid(im) = True
      Next im
      Elem(elementId).TangentDirty = False
      Exit Sub
    End If
  End If
  Elem(elementId).Dmat(0, 0) = Material(materialIndex).ElasticD00
  Elem(elementId).Dmat(0, 1) = Material(materialIndex).ElasticD01
  Elem(elementId).Dmat(0, 2) = 0#
  Elem(elementId).Dmat(1, 0) = Material(materialIndex).ElasticD01
  Elem(elementId).Dmat(1, 1) = Material(materialIndex).ElasticD00
  Elem(elementId).Dmat(1, 2) = 0#
  Elem(elementId).Dmat(2, 0) = 0#
  Elem(elementId).Dmat(2, 1) = 0#
  Elem(elementId).Dmat(2, 2) = Material(materialIndex).ElasticD22
  For im = 0 To 3
    For i = 0 To 2
      For j = 0 To 2
        Elem(elementId).Dpmat(i, j, im) = Elem(elementId).Dmat(i, j)
      Next j
    Next i
  Next im
  SetSmat Elem(elementId).Dmat, Elem(elementId).bMat, Elem(elementId).Smat
  SetSmat Elem(elementId).Dmat, Elem(elementId).bMat, Elem(elementId).Spmat
  For im = 0 To 3
    Elem(elementId).SpmatValid(im) = True
  Next im
  P6EnsureGaussCache
  SetElmStiffness Material(materialIndex).thickness, Material(materialIndex).weight, Elem(elementId).bMat, Elem(elementId).Smat, Elem(elementId).kmat, Elem(elementId).ElmWeight, Elem(elementId).dj, Elem(elementId).n
  P6AddQ8HourglassStabilization Elem(elementId), Material(materialIndex).thickness, True
  Elem(elementId).TangentDirty = False
  P3ClearElemElasticKmat elementId
  If Not FEMGroundHasMaterial(materialIndex) Then P3MarkElemElasticKmat elementId, True
End Sub

Private Sub P3ApplyBirthDeathUpTo(ByVal lastIndex As Long)
  Dim i As Long, materialId As Long
  Dim lastI As Long
  lastI = lastIndex
  If lastI > P3StageN Then lastI = P3StageN
  For i = 1 To lastI
    If Not P3StageOn(i) Then GoTo NextBirthDeath
    If P3StageKind(i) = "BIRTH" Then
      materialId = 0
      If IsNumeric(P3StageGroup(i)) Then materialId = CLng(val(P3StageGroup(i)))
      If materialId > 0 Then P3SetMaterialElementsActive materialId, True
    ElseIf P3StageKind(i) = "DEATH" Then
      materialId = 0
      If IsNumeric(P3StageGroup(i)) Then materialId = CLng(val(P3StageGroup(i)))
      If materialId > 0 Then P3SetMaterialElementsActive materialId, False
    End If
NextBirthDeath:
  Next i
  P3ActiveSetGen = P3ActiveSetGen + 1
  If P3ActiveSetGen <= 0 Then P3ActiveSetGen = 1
  P3LoadIndexReady = False
  P6ScatterReady = False
End Sub

Public Sub P3AssembleSelfWeightOnly()
  Dim i As Long, j As Long, a As Long, b As Long, materialIndex As Long, dofId As Long
  Dim thickness As Double, gammaValue As Double, detJ As Double, dVolume As Double
  Dim dXdxi As Double, dYdxi As Double, dXdeta As Double, dYdeta As Double
  Dim xiValue As Double, etaValue As Double, shapeValue As Double
  Dim gaussXi(0 To 1) As Double, gaussW(0 To 1) As Double
  Dim shapeN(0 To 7) As Double, dNxi(0 To 7) As Double, dNeta(0 To 7) As Double
  gaussXi(0) = -0.5773502692: gaussXi(1) = 0.5773502692
  gaussW(0) = 1#: gaussW(1) = 1#
  If lastDof < 0 Then Exit Sub
  FEMWeightPrepare
  ReDim P3SelfWeightForce(lastDof)
  TotalSelfWeight = 0#
  For i = 0 To NumberOfElement - 1
    If Not P3IsElementActive(i) Then GoTo NextSelfWeightElement
    If Elem(i).IsJoint Then GoTo NextSelfWeightElement
    materialIndex = Elem(i).MatNo
    thickness = Material(materialIndex).thickness
    gammaValue = Material(materialIndex).weight
    For a = 0 To 1
      For b = 0 To 1
        xiValue = gaussXi(a)
        etaValue = gaussXi(b)
        FEMShapeForElement i, xiValue, etaValue, shapeN, dNxi, dNeta
        dXdxi = 0#: dYdxi = 0#: dXdeta = 0#: dYdeta = 0#
        For j = 0 To 7
          dXdxi = dXdxi + dNxi(j) * Elem(i).x(j)
          dYdxi = dYdxi + dNxi(j) * Elem(i).y(j)
          dXdeta = dXdeta + dNeta(j) * Elem(i).x(j)
          dYdeta = dYdeta + dNeta(j) * Elem(i).y(j)
        Next j
        gammaValue = FEMWeightAt(i, shapeN)
        detJ = dXdxi * dYdeta - dYdxi * dXdeta
        dVolume = detJ * gaussW(a) * gaussW(b) * thickness
        TotalSelfWeight = TotalSelfWeight + gammaValue * dVolume
        For j = 0 To 7
          shapeValue = gammaValue * shapeN(j) * dVolume
          dofId = 2 * Elem(i).node(j)
          If dofId >= 0 And dofId < nDof Then
            P3SelfWeightForce(dofId) = P3SelfWeightForce(dofId) + shapeValue * nh
            P3SelfWeightForce(dofId + 1) = P3SelfWeightForce(dofId + 1) + shapeValue * nv
          End If
        Next j
      Next b
    Next a
NextSelfWeightElement:
  Next i
  GWAddSurfaceForce P3SelfWeightForce
End Sub

Private Sub P3CaptureSupportBoundary()
  Dim i As Long
  If lastDof < 0 Then Exit Sub
  ReDim P3SupportNodeCond(lastDof)
  ReDim P3SupportBoundaryDisp(lastDof)
  ReDim P3OrphanHeld(lastDof)
  For i = 0 To lastDof
    P3SupportNodeCond(i) = NodeCond(i)
    P3SupportBoundaryDisp(i) = P3BoundaryDisp(i)
    P3OrphanHeld(i) = False
  Next i
  P3SupportCondReady = True
End Sub

Private Sub P3RestoreSupportBoundary()
  Dim i As Long
  If lastDof < 0 Then Exit Sub
  If Not P3SupportCondReady Then Exit Sub
  For i = 0 To lastDof
    NodeCond(i) = P3SupportNodeCond(i)
    P3BoundaryDisp(i) = P3SupportBoundaryDisp(i)
  Next i
  P3BumpConstraintGeneration
End Sub

Public Sub P3HoldOrphanDofs()
  Dim elementId As Long, j As Long, orig As Long, freeNode As Long, internalNode As Long, dofId As Long
  Dim connected() As Boolean
  If NumberOfFreeNode <= 0 Then Exit Sub
  ReDim connected(0 To NumberOfFreeNode - 1)
  If lastDof >= 0 Then
    If Not P3SupportCondReady Then
      P3CaptureSupportBoundary
    ElseIf (Not P3OrphanHeldAllocated()) Then
      ReDim P3OrphanHeld(lastDof)
    End If
  End If
  For elementId = 0 To NumberOfElement - 1
    If P3IsElementActive(elementId) Then
      For j = 0 To 7
        freeNode = Elem(elementId).node(j)
        If freeNode >= 0 And freeNode <= UBound(connected) Then connected(freeNode) = True
      Next j
    End If
  Next elementId
  For orig = 0 To NumberOfNode - 1
    If orig < LBound(FEMFreeNodeMap) Or orig > UBound(FEMFreeNodeMap) Then GoTo NextOrphanNode
    freeNode = FEMFreeNodeMap(orig)
    If freeNode < 0 Then GoTo NextOrphanNode
    internalNode = P6GetInternalFreeNode(freeNode)
    If internalNode < 0 Or internalNode >= NumberOfFreeNode Then GoTo NextOrphanNode
    If Not connected(internalNode) Then
      For dofId = internalNode * 2 To internalNode * 2 + 1
        If dofId >= 0 And dofId <= lastDof Then
          NodeCond(dofId) = 1
          P3BoundaryDisp(dofId) = TDisp(dofId)
          If P3OrphanHeldAllocated() Then P3OrphanHeld(dofId) = True
        End If
      Next dofId
    Else
      For dofId = internalNode * 2 To internalNode * 2 + 1
        If dofId >= 0 And dofId <= lastDof Then
          If P3OrphanHeldAllocated() Then
            If P3OrphanHeld(dofId) Then
              NodeCond(dofId) = P3SupportNodeCond(dofId)
              P3BoundaryDisp(dofId) = P3SupportBoundaryDisp(dofId)
              P3OrphanHeld(dofId) = False
            End If
          End If
        End If
      Next dofId
    End If
NextOrphanNode:
  Next orig
  P3BumpConstraintGeneration
End Sub

Private Function P3OrphanHeldAllocated() As Boolean
  On Error GoTo NotAllocated
  If lastDof < 0 Then Exit Function
  P3OrphanHeldAllocated = (UBound(P3OrphanHeld) >= lastDof)
  Exit Function
NotAllocated:
  P3OrphanHeldAllocated = False
End Function

Public Sub P3BumpConstraintGeneration()
  P3ConstraintGeneration = P3ConstraintGeneration + 1
  If P3ConstraintGeneration <= 0 Then P3ConstraintGeneration = 1
  P6InvalidateCSRConstraintCache
End Sub

Private Function P3JointContactChangedSinceFactor() As Boolean
  Dim i As Long, k As Long, gp As Long
  P3JointContactChangedSinceFactor = False
  If FaceSupportContactChanged() Then P3JointContactChangedSinceFactor = True: Exit Function
  If Not P3HasJointElements Then Exit Function
  If Not P6FactorReady Then
    P3JointContactChangedSinceFactor = True
    Exit Function
  End If
  If P6FactorJointContactN < 1 Then
    P3JointContactChangedSinceFactor = True
    Exit Function
  End If
  For i = 0 To P6FactorJointContactN - 1
    k = P6FactorJointElem(i)
    If k < 0 Or k > NumberOfElement - 1 Then
      P3JointContactChangedSinceFactor = True
      Exit Function
    End If
    For gp = 0 To 2
      If P3JointTangentState(k, gp) <> P6FactorJointContact(gp, i) Then
        P3JointContactChangedSinceFactor = True
        Exit Function
      End If
    Next gp
  Next i
End Function

Public Function P3FactorPlasticXorCount() As Long
  Dim k As Long, gp As Long, nXor As Long, bitValue As Long, oldOn As Boolean, nowOn As Boolean
  P3FactorPlasticXorCount = 0
  If NumberOfElement < 1 Then Exit Function
  If P6FactorYieldMaskN <> NumberOfElement Then
    P3FactorPlasticXorCount = P3ActivePlasticPointCount + 1
    Exit Function
  End If
  nXor = 0
  For k = 0 To NumberOfElement - 1
    If P3IsElementActive(k) Then
      bitValue = 1
      For gp = 0 To 3
        nowOn = Elem(k).P2Yielded(gp)
        oldOn = ((P6FactorYieldMask(k) And bitValue) <> 0)
        If nowOn Xor oldOn Then nXor = nXor + 1
        bitValue = bitValue * 2
      Next gp
    End If
  Next k
  P3FactorPlasticXorCount = nXor
End Function

Private Function P3AnyTangentDirty() As Boolean
  Dim k As Long
  P3AnyTangentDirty = False
  If mRestoredDirtyFlag Then
    P3AnyTangentDirty = True
    Exit Function
  End If
  If NumberOfElement < 1 Then Exit Function
  On Error GoTo DirtySkip
  For k = 0 To NumberOfElement - 1
    If P3IsElementActive(k) Then
      If Elem(k).TangentDirty Then
        P3AnyTangentDirty = True
        Exit Function
      End If
    End If
  Next k
  Exit Function
DirtySkip:
  Err.Clear
  P3AnyTangentDirty = True
End Function

Private Function GetNewtonPolicy(ByVal analysisKind As String) As NewtonPolicy
  Select Case UCase$(Trim$(analysisKind))
    Case "GRAVITY"
      GetNewtonPolicy = NP_NORMAL
    Case "SRM"
      GetNewtonPolicy = NP_ROBUST_SRM
    Case Else
      GetNewtonPolicy = NP_NORMAL
  End Select
End Function

Private Sub P3ApplyNewtonPolicy(ByVal analysisKind As String)
  Dim enabledText As String
  If P3SrmTrialRunning Then
    P3NewtonPolicy = GetNewtonPolicy("SRM")
  Else
    P3NewtonPolicy = GetNewtonPolicy(analysisKind)
  End If
  P3Ls50Enabled = (P3NewtonPolicy = NP_ROBUST_SRM)
  P6LimitMonitorOn = P3Ls50Enabled
  If P3Ls50Enabled Then
    enabledText = "1"
  Else
    enabledText = "0"
  End If
  If P3NewtonPolicy = NP_ROBUST_SRM Then
    FEMAppendRunLog "NEWTON", "POLICY", "NewtonPolicy=ROBUST_SRM;LS50Enabled=" & enabledText
  Else
    FEMAppendRunLog "NEWTON", "POLICY", "NewtonPolicy=NORMAL;LS50Enabled=" & enabledText
  End If
End Sub

Private Function CanReuseFactorAfterLineSearch(ByVal policy As NewtonPolicy, ByVal alpha As Double, ByVal qLS As Double, ByVal residualGrowing As Boolean, ByVal justCutback As Boolean, ByVal activeSetForced As Boolean, ByVal factorValid As Boolean) As Boolean
  CanReuseFactorAfterLineSearch = False
  If policy <> NP_ROBUST_SRM Then
    P6Ls50GatePolicy = P6Ls50GatePolicy + 1
    Exit Function
  End If
  If Not P3Ls50Enabled Then
    P6Ls50GateDisabled = P6Ls50GateDisabled + 1
    Exit Function
  End If
  If Not factorValid Then
    P6Ls50GateFactor = P6Ls50GateFactor + 1
    Exit Function
  End If
  If justCutback Then
    P6Ls50GateCutback = P6Ls50GateCutback + 1
    Exit Function
  End If
  If activeSetForced Then
    P6Ls50GateActive = P6Ls50GateActive + 1
    Exit Function
  End If
  If residualGrowing Then
    P6Ls50GateResidual = P6Ls50GateResidual + 1
    Exit Function
  End If
  If Abs(alpha - 0.5) > 0.000000000001 Then
    P6Ls50GateAlpha = P6Ls50GateAlpha + 1
    Exit Function
  End If
  If qLS > 0.7 Then
    P6Ls50GateQls = P6Ls50GateQls + 1
    Exit Function
  End If
  CanReuseFactorAfterLineSearch = True
End Function

Private Function NextFsByBracket(ByVal fsLower As Double, ByVal fsUpper As Double, ByVal targetTol As Double) As Double
  Dim width As Double, mid As Double, frac As Double
  Dim passCost As Double, failCost As Double, totalCost As Double
  width = fsUpper - fsLower
  If P3SrmWidthReached(fsLower, fsUpper, targetTol) Then
    NextFsByBracket = fsLower
    Exit Function
  End If
  mid = 0.5 * (fsLower + fsUpper)
  If Not V3CostSearchEnabled Then
    NextFsByBracket = mid
    Exit Function
  End If
  V3BracketStep = V3BracketStep + 1
  If (V3BracketStep Mod 2) = 1 Then
    NextFsByBracket = mid
    Exit Function
  End If
  If width <= 2# * targetTol Then
    NextFsByBracket = mid
    Exit Function
  End If
  If V3PassCostSamples < 1 Or V3FailCostSamples < 1 Then
    NextFsByBracket = mid
    Exit Function
  End If
  passCost = V3LastPassCostSec
  failCost = V3LastFailCostSec
  totalCost = passCost + failCost
  If passCost <= 0# Or failCost <= 0# Or totalCost <= 0# Then
    NextFsByBracket = mid
    Exit Function
  End If
  ' Spend more interval on the cheaper side, while staying guarded.
  frac = passCost / totalCost
  If frac < 0.35 Then frac = 0.35
  If frac > 0.65 Then frac = 0.65
  NextFsByBracket = fsLower + frac * width
  If NextFsByBracket <= fsLower Or NextFsByBracket >= fsUpper Then NextFsByBracket = mid
  If AccelTrace Then P6SolverEvent "SRM_COST_SEARCH", "lower=" & Format$(fsLower, "0.000000000000") & ";upper=" & Format$(fsUpper, "0.000000000000") & ";next=" & Format$(NextFsByBracket, "0.000000000000") & ";pass_cost=" & Format$(passCost, "0.000") & ";fail_cost=" & Format$(failCost, "0.000")
End Function

Private Sub P3PublishFos(ByVal fsPass As Double, ByVal fsFail As Double, ByVal haveFail As Boolean, Optional ByVal analyticUpper As Boolean = False)
  Dim displayFormat As String
  displayFormat = "0.000"
  If analyticUpper Then displayFormat = "0.000000"
  P3FosPass = fsPass
  If haveFail And analyticUpper Then
    If Abs(fsFail - fsPass) <= 0.0000001 Then
      P3FosInterpretation = "FEM_ANALYTIC_UPPER_REACHED"
    Else
      P3FosInterpretation = "FEM_ANALYTIC_UPPER_INTERVAL"
    End If
  ElseIf haveFail Then
    P3FosInterpretation = "NUMERICAL_BRACKET"
  ElseIf P6ReadSetting("SRM_FIXED_FS", 0#) > 0# Then
    P3FosInterpretation = "FIXED_FS_VERIFIED"
  Else
    P3FosInterpretation = "LOWER_BOUND"
  End If
  P3FosBracket = haveFail
  If P3FosInterpretation = "FEM_ANALYTIC_UPPER_REACHED" Then
    P3FosFail = fsFail: P3FosMid = fsPass: P3FosWidth = 0#: P3FosBracket = False
    P3SrmNote = "FOS_PASS=" & Format$(fsPass, displayFormat) & " FOS_UPPER=" & Format$(fsFail, displayFormat) & " UPPER_ROLE=ANALYTIC_SURFACE_BOUND FOS_FAIL=NA FOS_WIDTH=NA"
  ElseIf haveFail And fsFail > fsPass Then
    P3FosFail = fsFail
    P3FosWidth = fsFail - fsPass
    P3FosMid = 0.5 * (fsPass + fsFail)
    P3SrmNote = "FOS_PASS=" & Format$(fsPass, displayFormat)
    If analyticUpper Then
      P3SrmNote = P3SrmNote & " FOS_UPPER=" & Format$(fsFail, displayFormat) & " UPPER_ROLE=ANALYTIC_SURFACE_BOUND"
    Else
      P3SrmNote = P3SrmNote & " FOS_FAIL=" & Format$(fsFail, "0.000")
    End If
    P3SrmNote = P3SrmNote & " FOS_MID=" & Format$(P3FosMid, displayFormat)
    P3SrmNote = P3SrmNote & " FOS_WIDTH=" & Format$(P3FosWidth, displayFormat)
    P3SrmNote = P3SrmNote & " FOS=" & Format$(P3FosMid, displayFormat) & " ± " & Format$(P3FosWidth * 0.5, displayFormat)
  Else
    P3FosFail = 0#
    P3FosMid = fsPass
    P3FosWidth = 0#
    P3FosBracket = False
    P3SrmNote = "FOS_PASS=" & Format$(fsPass, "0.000") & " FOS_FAIL=NA FOS_MID=" & Format$(fsPass, "0.000") & " FOS_WIDTH=NA"
  End If
  P3SrmNote = P3SrmNote & " 試行=" & CStr(P3SrmTrialCount) & " 判定=" & P3FosInterpretation
  If analyticUpper Then
    If P3FosInterpretation = "FEM_ANALYTIC_UPPER_REACHED" Then
      P3SrmNote = P3SrmNote & "（解析上限に到達した収束試行。上限照合の許容差内。物理破壊・厳密下界・設計安全率の確定値ではありません）"
    Else
      P3SrmNote = P3SrmNote & "（FEM収束試行と表層の解析上限による推定区間。メッシュ検証が必要。上端は数値非収束・物理破壊の試行値ではありません）"
    End If
  ElseIf haveFail Then
    P3SrmNote = P3SrmNote & "（収束境界の推定。物理破壊・設計安全率の確定値ではありません）"
  End If
End Sub

Private Function P3FosDisplayFs() As Double
  If P3FosInterpretation = "UNDETERMINED" Then Exit Function
  If P3FosBracket Then
    P3FosDisplayFs = P3FosMid
  ElseIf P3FosPass > 0# Then
    P3FosDisplayFs = P3FosPass
  Else
    P3FosDisplayFs = FSS
  End If
End Function

Private Sub InvalidateTangent(ByVal reason As String)
  P6FactorReady = False
  P3ForceTangentRebuild = True
  P3ForceRebuildReason = reason
  P3Ls50Pending = False
  P3Ls50Watch = False
  P3LastRebuildWhy = reason
  AccelRecordReason reason
  P3AccelResetAA
  Select Case reason
    Case "FIRST"
      P6PerfRebuildFirst = P6PerfRebuildFirst + 1
    Case "RESID"
      P6PerfRebuildResidual = P6PerfRebuildResidual + 1
    Case "STAG", "LS50_STAGNATION"
      P6PerfRebuildStale = P6PerfRebuildStale + 1
    Case "ACTIVE"
      P6PerfRebuildActiveSet = P6PerfRebuildActiveSet + 1
    Case "FACINV"
      P6PerfRebuildFactorInvalid = P6PerfRebuildFactorInvalid + 1
    Case Else
      P6PerfRebuildForce = P6PerfRebuildForce + 1
      Select Case reason
        Case "STAGE_START"
          P6PerfRebuildForceStart = P6PerfRebuildForceStart + 1
        Case "CUTBACK"
          P6PerfRebuildForceCutback = P6PerfRebuildForceCutback + 1
        Case "LINESEARCH_CUT"
          P6PerfRebuildForceLsCut = P6PerfRebuildForceLsCut + 1
        Case "LINESEARCH_RETRY"
          P6PerfRebuildForceLsRetry = P6PerfRebuildForceLsRetry + 1
        Case Else
          P6PerfRebuildForceLsOk = P6PerfRebuildForceLsOk + 1
      End Select
  End Select
End Sub

Private Function P3ShouldRebuildTangent(ByVal localIteration As Long, ByVal residualNow As Double) As Boolean
  Dim plasticJump As Long, plasticRef As Long, xorLimit As Long, factorXor As Long
  Dim ls50 As Boolean, watch As Boolean, heldReason As String
  Dim v2Eligible As Boolean, v2Path As Long, gateReason As String
  P3ShouldRebuildTangent = True
  If P3FlowPolicyIsInconsistent() Then
    If P3IncoElasticCorrection Then
      P3ShouldRebuildTangent = (localIteration = 0 Or P3ForceTangentRebuild Or P3JointContactChangedSinceFactor())
      P3ForceTangentRebuild = False: P3ForceRebuildReason = vbNullString
      Exit Function
    End If
    ' Full Newton: no stale/symmetrized factor or LS50 reuse for this path.
    P3ForceTangentRebuild = False
    P3ForceRebuildReason = vbNullString
    Exit Function
  End If
  v2Eligible = (localIteration = 0 And AccelV2a And Not AccelBaselineRetry And AccelIncrementEligible And Not P3AfterCutback)
  v2Path = AdaptiveV2aPath()
  ls50 = P3Ls50Pending
  watch = P3Ls50Watch
  P3Ls50Pending = False
  P3Ls50Watch = False
  If P3ForceTangentRebuild Then
    If v2Eligible Then PolicyLogGate v2Path, "FORCE_REBUILD"
    heldReason = P3ForceRebuildReason
    P3ForceTangentRebuild = False
    P3ForceRebuildReason = vbNullString
    InvalidateTangent heldReason
    P3ForceTangentRebuild = False
    Exit Function
  End If
  If Not P6CanReuseAssembledFactor() Then
    If v2Eligible Then PolicyLogGate v2Path, "FACTOR_INVALID"
    InvalidateTangent "FACINV"
    P3ForceTangentRebuild = False
    Exit Function
  End If
  factorXor = P3FactorPlasticXorCount()
  If AccelFirstReusePending And localIteration > 0 Then
    AccelFirstReusePending = False
    If P3PrevResidualNorm <= 0# Or residualNow > 0.7 * P3PrevResidualNorm Then
      InvalidateTangent "V2A_POOR_REDUCTION"
      P3ForceTangentRebuild = False
      Exit Function
    End If
  End If
  If localIteration <= 0 And StepRecoveryFreshLU() Then
    If v2Eligible Then
      PolicyLogGate v2Path, "STEP_PROBE_FRESH_LU"
      StepRecoveryNoteFreshLUSkip
    End If
    InvalidateTangent "STEP_PROBE_FRESH_LU"
    P3ForceTangentRebuild = False
    Exit Function
  End If
  If localIteration <= 0 Then
    If AccelV2a And Not AccelBaselineRetry And AccelIncrementEligible And Not P3AfterCutback And (P3ActivePlasticPointCount <> 0 Or P3AnyTangentDirty()) Then
      If AdaptiveAllowMethod(2) Then
      If factorXor = 0 Then
        If AccelSmallTangentChange(gateReason) Then
        AccelFirstReusePending = True
        AccelFirstReuseCount = AccelFirstReuseCount + 1
        If AccelV2aPreviousIterations > 5 Then AccelV2aLongReuses = AccelV2aLongReuses + 1
        AdaptiveUseMethod 2
        AdaptiveV2aBeginUse
        P3ShouldRebuildTangent = False
        If AccelTrace Then P6SolverEvent "V2A_FIRST_REUSE", "approximate_jacobian=True;previous_iterations=" & CStr(AccelV2aPreviousIterations) & ";predictor_history=" & CStr(AccelHistoryReady) & ";long_increment=" & CStr(AccelV2aPreviousIterations > 5)
        Exit Function
        Else
          PolicyLogGate v2Path, gateReason
        End If
      Else
        PolicyLogGate v2Path, "PLASTIC_XOR"
      End If
      End If
    ElseIf v2Eligible Then
      PolicyLogGate v2Path, "ELASTIC_REUSE"
    End If
    If P3ActivePlasticPointCount <> 0 Or factorXor <> 0 Or P3JointContactChangedSinceFactor() Or P3AnyTangentDirty() Then
      InvalidateTangent "FIRST"
      P3ForceTangentRebuild = False
      Exit Function
    End If
    P3ShouldRebuildTangent = False
    Exit Function
  End If
  If factorXor > 0 Then
    plasticRef = P3ActivePlasticPointCount
    If P6FactorActivePlastic > plasticRef Then plasticRef = P6FactorActivePlastic
    xorLimit = plasticRef \ 10
    If xorLimit < 2 Then xorLimit = 2
    If factorXor > xorLimit Then
      InvalidateTangent "ACTIVE"
      P3ForceTangentRebuild = False
      Exit Function
    End If
  End If
  plasticJump = P3ActivePlasticPointCount - P6FactorActivePlastic
  If plasticJump < 0 Then plasticJump = -plasticJump
  If plasticJump > (P6FactorActivePlastic \ 10) + 1 Then
    InvalidateTangent "ACTIVE"
    P3ForceTangentRebuild = False
    Exit Function
  End If
  If watch Then
    If P3PrevResidualNorm > 0# Then
      If residualNow > P3PrevResidualNorm Then
        P6Ls50Worse = P6Ls50Worse + 1
        P6Ls50Event "LS50_REBUILD", "post;why=QNEXT"
        InvalidateTangent "LS50_QNEXT_BAD"
        P3ForceTangentRebuild = False
        Exit Function
      End If
      If residualNow > 0.7 * P3PrevResidualNorm Then
        P6Ls50Resid = P6Ls50Resid + 1
        P6Ls50Event "LS50_REBUILD", "post;why=RESID"
        InvalidateTangent "LS50"
        P3ForceTangentRebuild = False
        Exit Function
      End If
    End If
    If P3TangentStaleIters >= 3 Then
      P3TangentStaleIters = 0
      P6Ls50Stag = P6Ls50Stag + 1
      P6Ls50Event "LS50_REBUILD", "post;why=STAG"
      InvalidateTangent "LS50_STAGNATION"
      P3ForceTangentRebuild = False
      Exit Function
    End If
    P6Ls50Event "LS50_REUSE", "post;why=RECOVERED"
  End If
  If ls50 Then
    P6Ls50Tried = P6Ls50Tried + 1
    If P3PrevResidualNorm > 0# Then
      If residualNow > P3PrevResidualNorm Then
        P6Ls50Worse = P6Ls50Worse + 1
        P6Ls50Event "LS50_REBUILD", "pre;why=QNEXT"
        InvalidateTangent "LS50_QNEXT_BAD"
        P3ForceTangentRebuild = False
        Exit Function
      End If
      If residualNow > 0.7 * P3PrevResidualNorm Then
        P6Ls50Resid = P6Ls50Resid + 1
        P6Ls50Event "LS50_REBUILD", "pre;why=RESID"
        InvalidateTangent "LS50"
        P3ForceTangentRebuild = False
        Exit Function
      End If
    End If
    P3TangentStaleIters = P3TangentStaleIters + 1
    If P3TangentStaleIters >= 3 Then
      P3TangentStaleIters = 0
      P6Ls50Stag = P6Ls50Stag + 1
      P6Ls50Event "LS50_REBUILD", "pre;why=STAG"
      InvalidateTangent "LS50_STAGNATION"
      P3ForceTangentRebuild = False
      Exit Function
    End If
    P6Ls50Ok = P6Ls50Ok + 1
    P6Ls50Event "LS50_REUSE", "pre"
    P6Ls50Saved = P6Ls50Saved + 1
    P3Ls50Watch = True
    P3ShouldRebuildTangent = False
    Exit Function
  End If
  If P3PrevResidualNorm > 0# Then
    If residualNow > 0.7 * P3PrevResidualNorm Then
      If Not AccelCostAllowsReuse(residualNow / P3PrevResidualNorm) Then
        InvalidateTangent "RESID"
        P3ForceTangentRebuild = False
        Exit Function
      End If
    End If
  End If
  P3TangentStaleIters = P3TangentStaleIters + 1
  If P3TangentStaleIters >= 3 Then
    P3TangentStaleIters = 0
    InvalidateTangent "STAG"
    P3ForceTangentRebuild = False
    Exit Function
  End If
  P3ShouldRebuildTangent = False
End Function

Private Sub P3RequestTangentRebuild(ByVal reasonText As String)
  ' Flag only. Counting and P6FactorReady=False happen when the next Newton rebuilds.
  ' An LS50 accept can still clear the flag and keep the current factor.
  P3ForceTangentRebuild = True
  P3ForceRebuildReason = reasonText
  P3Ls50Pending = False
End Sub

Private Function P3ActiveSetForcesRebuild() As Boolean
  Dim plasticJump As Long, plasticRef As Long, xorLimit As Long, factorXor As Long
  P3ActiveSetForcesRebuild = False
  factorXor = P3FactorPlasticXorCount()
  If factorXor > 0 Then
    plasticRef = P3ActivePlasticPointCount
    If P6FactorActivePlastic > plasticRef Then plasticRef = P6FactorActivePlastic
    xorLimit = plasticRef \ 10
    If xorLimit < 2 Then xorLimit = 2
    If factorXor > xorLimit Then
      P3ActiveSetForcesRebuild = True
      Exit Function
    End If
  End If
  plasticJump = P3ActivePlasticPointCount - P6FactorActivePlastic
  If plasticJump < 0 Then plasticJump = -plasticJump
  If plasticJump > (P6FactorActivePlastic \ 10) + 1 Then P3ActiveSetForcesRebuild = True
  If P3JointContactChangedSinceFactor() Then P3ActiveSetForcesRebuild = True
End Function

Private Sub P3AcceptDampedLineSearch(ByVal alpha As Double, ByVal residualBefore As Double)
  Dim q As Double
  Dim growing As Boolean
  P6LsNoteAccept alpha, True
  P6LsNoteQ residualBefore, ResidualNormFree
  q = 2#
  If residualBefore > 0# Then q = ResidualNormFree / residualBefore
  growing = (residualBefore > 0# And ResidualNormFree > residualBefore)
  If CanReuseFactorAfterLineSearch(P3NewtonPolicy, alpha, q, growing, P3AfterCutback, P3ActiveSetForcesRebuild(), P6CanReuseAssembledFactor()) Then
    P3ForceTangentRebuild = False
    P3ForceRebuildReason = vbNullString
    P3Ls50Pending = True
  Else
    P3RequestTangentRebuild "LINESEARCH_OK"
  End If
End Sub

Private Function P3RebuildTangentFromSpmat() As Boolean
  Dim k As Long, materialIndex As Long, im As Long, i As Long, j As Long
  Dim hasSpmat As Boolean, wantHg As Integer, usedElasticFallback As Boolean, anyYielded As Boolean
  Dim t0 As Double
  Dim errNum As Long, errSrc As String, errDesc As String
  Dim nativeTangent As Boolean, hgApplied As Long, unsymFlag As Boolean, nativeTangentAllowed As Boolean
  Dim apexDamped As Boolean, apexEnabled As Boolean, apexDamping As Double, elasticCorrectionK(0 To 15, 0 To 15) As Double, correctionWeight As Double
  P3RebuildTangentFromSpmat = False
  FEMLastProc = "P3RebuildTangentFromSpmat"
  t0 = Timer
  On Error GoTo TangentFail
  apexEnabled = (P6ReadSetting("MC_APEX_CORRECTION", 0#) = 1# Or (P6ReadSetting("MC_ZERO_PSI_C0_TENSION_APEX", 0#) = 1# And P3FlowPolicyIsInconsistent()))
  apexDamped = (apexEnabled And Not P3IncoElasticCorrection)
  apexDamping = P6ReadSetting("MC_TENSION_APEX_DAMPING", 0.05)
  If apexDamped And (Not P2IsFinite(apexDamping) Or apexDamping <= 0# Or apexDamping > 1#) Then Err.Raise vbObjectError + 3248, , "MC_TENSION_APEX_DAMPING requires 0 < ratio <= 1."
  If apexDamped Then P6SolverEvent "TENSION_APEX_DAMPED_CORRECTION", "elastic_fraction=" & CStr(apexDamping) & ";force_law=UNCHANGED"
TensionApexCorrectionRetry:
  P6EnsureGaussCache
  If Not (P3SrmEnabled And Not P3IncoElasticCorrection) Then wantHg = 2 Else wantHg = 1
  If mLastTangentApplyHg <> 0 And mLastTangentApplyHg <> wantHg Then P3MarkAllTangentDirty
  mLastTangentApplyHg = wantHg
  P3EnsureElasticKmatCache
  ' Native element tangents (Spmat repair + SetElmStiffness) for all eligible
  ' elements in one call; hourglass, checks and flags stay below in VBA.
  nativeTangent = False
  nativeTangentAllowed = FEMMatAvailable()
  If GWActive And P6ReadSetting("NATIVE_WATER_TANGENT", 0#) = 1# Then nativeTangentAllowed = FEMMatAvailable(True)
  If nativeTangentAllowed Then nativeTangent = FEMMatTangent(P3IncoElasticCorrection, P3FlowPolicyIsInconsistent())
  hgApplied = -1
  If nativeTangent Then
    hgApplied = FEMKernHgApply(wantHg = 2)
    If hgApplied > 0 Then P6HourglassReuseCount = P6HourglassReuseCount + hgApplied
  End If
  For k = 0 To NumberOfElement - 1
    If P3IsElementActive(k) Then
      materialIndex = Elem(k).MatNo
      If Elem(k).IsJoint Then
        P3JointEval k, False
        ' Retain the complete joint tangent for the nonsymmetric path.
        Elem(k).TangentDirty = False
        P3TangentDirtyRebuildCount = P3TangentDirtyRebuildCount + 1
        GoTo NextTangentElement
      End If
      ' A rejected line-search probe restores committed material flags but the
      ' assembled kmat can still belong to the previous trial. Full Newton must
      ' rebuild every active element from the currently evaluated Spmat.
      If Not Elem(k).TangentDirty And Not P3FlowPolicyIsInconsistent() Then GoTo NextTangentElement
      If materialIndex >= 0 And materialIndex <= UBound(Material) Then
        If nativeTangent Then hasSpmat = FEMMatTangentDone(k) Else hasSpmat = False
        If Not hasSpmat Then
        For im = 0 To 3
          If Not Elem(k).SpmatValid(im) Then
            For i = 0 To 2
              For j = 0 To 15
                Elem(k).Spmat(i, j, im) = Elem(k).Smat(i, j, im)
              Next j
            Next i
          End If
        Next im
        If P3IncoElasticCorrection Then
          ' Only the correction operator changes. Trial stress/flow/yield and
          ' the actual internal force continue to use the same material law.
          SetElmStiffness Material(materialIndex).thickness, Material(materialIndex).weight, Elem(k).bMat, Elem(k).Smat, Elem(k).kmat, Elem(k).ElmWeight, Elem(k).dj, Elem(k).n
        Else
        SetElmStiffness Material(materialIndex).thickness, Material(materialIndex).weight, Elem(k).bMat, Elem(k).Spmat, Elem(k).kmat, Elem(k).ElmWeight, Elem(k).dj, Elem(k).n
        End If
        End If
        ' Full Newton uses the material force's derivative. Retain numerical
        ' stabilization only in the elastic fallback correction operator.
        If hgApplied >= 0 And FEMKernHgDone(k) Then
          unsymFlag = FEMKernUnsym(k)
        Else
          If wantHg = 2 Then P6AddQ8HourglassStabilization Elem(k), Material(materialIndex).thickness, True
          unsymFlag = False
          If Not P6NeedsFullNonsymmetric() Then unsymFlag = P3KmatIsUnsymmetric(Elem(k).kmat)
        End If
        usedElasticFallback = False
        If Not P6NeedsFullNonsymmetric() And unsymFlag Then
          ' A composed associated substep map can have a genuinely nonsymmetric
          ' derivative. Preserve that material derivative and use a compatible
          ' elastic correction operator; never discard its antisymmetric part.
          If P3TryAssociatedElasticCorrection(k) Then unsymFlag = False: usedElasticFallback = True
        End If
        If Not P6NeedsFullNonsymmetric() And unsymFlag Then
          SetAnalysisFailure RESULT_MATERIAL_ERROR, "対称BAND用の要素接線で非対称を検出しました。材料の流れ則と構成則の接線評価を確認してください。要素=" & CStr(k + 1), vbObjectError + 3240, k + 1, -1, CurrentIncrement, CurrentIteration
          GoTo TangentDone
        End If
        If apexDamped And Not P3IncoElasticCorrection Then
          P3AddApexElasticCorrection k, apexDamping, elasticCorrectionK, correctionWeight
        End If
        P6InvalidateElemKmatMetric k
        If apexDamped And Not P3IncoElasticCorrection Then
          P3ClearElemElasticKmat k
        ElseIf FEMGroundHasMaterial(materialIndex) Then
          P3ClearElemElasticKmat k
        ElseIf usedElasticFallback Then
          P3MarkElemElasticKmat k, True
        ElseIf P3IncoElasticCorrection Then
          P3MarkElemElasticKmat k, (wantHg = 2)
        Else
          anyYielded = False
          For im = 0 To 3
            If Elem(k).P2Yielded(im) Then anyYielded = True: Exit For
          Next im
          If Not anyYielded Then
            P3MarkElemElasticKmat k, (wantHg = 2)
          Else
            P3ClearElemElasticKmat k
          End If
        End If
        Elem(k).TangentDirty = False
        P3TangentDirtyRebuildCount = P3TangentDirtyRebuildCount + 1
      End If
    End If
NextTangentElement:
  Next k
  mRestoredDirtyFlag = False
  P6InvalidateNumericTangent
  SetTotalMat
  P3LastTangentPlasticCount = P3ActivePlasticPointCount
  P3TangentStaleIters = 0
  P3RebuildTangentFromSpmat = True
  P3TangentJustRebuilt = True
  GoTo TangentDone
TangentFail:
  If ResultStatus = RESULT_GLOBAL_SINGULAR And apexEnabled And Not P3IncoElasticCorrection Then
    ' A trial apex can have zero tangent before global equilibrium. Retry
    ' only the correction operator; keep the constitutive force, committed
    ' state, residual acceptance and physical failure classification intact.
    If Not apexDamped Then
      apexDamped = True
      P6SolverEvent "TENSION_APEX_DAMPED_CORRECTION", "reason=ZERO_TRIAL_TANGENT;elastic_fraction=" & CStr(apexDamping) & ";force_law=UNCHANGED"
    Else
      P3IncoElasticCorrection = True
      P6SolverEvent "TENSION_APEX_ELASTIC_CORRECTION", "reason=DAMPED_TANGENT_REJECTED;force_law=UNCHANGED"
    End If
    P3ClearTransientFailure
    P3MarkAllTangentDirty
    Resume TensionApexCorrectionRetry
  End If
  errNum = Err.number
  errSrc = Err.source
  errDesc = Err.description
  Resume TangentDone
TangentDone:
  On Error GoTo 0
  P6ProfTangentCount = P6ProfTangentCount + 1
  P6ProfTangentMs = P6ProfTangentMs + P6ElapsedMs(t0)
  If errNum <> 0 Then Err.Raise errNum, errSrc, errDesc
End Function

Private Sub P3CommitLoadLock(ByVal lockSelfWeight As Boolean, ByVal lockApplied As Boolean)
  Dim i As Long, swReady As Boolean, apReady As Boolean
  If lastDof < 0 Then Exit Sub
  swReady = False
  apReady = False
  On Error Resume Next
  swReady = (UBound(P3LockedSelfWeight) = lastDof)
  apReady = (UBound(P3LockedApplied) = lastDof)
  Err.Clear
  On Error GoTo 0
  If lockSelfWeight And Not swReady Then ReDim P3LockedSelfWeight(lastDof)
  If lockApplied And Not apReady Then ReDim P3LockedApplied(lastDof)
  ReDim P3CommittedNodeCond(lastDof)
  ReDim P3CommittedBoundaryDisp(lastDof)
  For i = 0 To lastDof
    If lockSelfWeight Then P3LockedSelfWeight(i) = P3SelfWeightForce(i)
    If lockApplied Then P3LockedApplied(i) = P3AppliedForce(i)
    P3CommittedNodeCond(i) = NodeCond(i)
    P3CommittedBoundaryDisp(i) = P3BoundaryDisp(i)
  Next i
  P3CommittedBoundaryReady = True
End Sub

Private Sub P3RefreshActiveStiffness()
  P6InvalidateTangentGeneration
  SetTotalMat
End Sub

Private Sub P3ApplyPrefixState()
  Dim i As Long
  P3InitElementActive
  P3ApplyBirthDeathUpTo P3ActivePrefix
  If lastDof >= 0 Then
    If Not P3SupportCondReady Then
      P3CaptureSupportBoundary
    Else
      P3RestoreSupportBoundary
    End If
  End If
  P3OverlayLoadingSheet
  P3HoldOrphanDofs
  P3AssembleSelfWeightOnly
End Sub

Private Function P3TryAssociatedElasticCorrection(ByVal elementId As Long) As Boolean
  Dim materialId As Long, gp As Long, substeps As Long
  ' This is a modified-Newton correction only. Stmat, mStmat, Dpmat and
  ' Spmat still contain the unchanged stress update and actual derivative.
  ' The existing residual/correction tests, line search and budgets decide
  ' acceptance. No physical stiffness, strength or convergence limit is added.
  If P6NeedsFullNonsymmetric() Then Exit Function
  If GWActive Or FSActive Or P6MixedUP Then Exit Function
  If elementId < 0 Or elementId >= NumberOfElement Then Exit Function
  If Elem(elementId).IsJoint Then Exit Function
  materialId = Elem(elementId).MatNo
  If materialId < 0 Or materialId >= NumberOfMaterial Then Exit Function
  If Abs(Material(materialId).fai - Material(materialId).psai) > 0.000000000001 Then Exit Function
  SetElmStiffness Material(materialId).thickness, Material(materialId).weight, Elem(elementId).bMat, Elem(elementId).Smat, Elem(elementId).kmat, Elem(elementId).ElmWeight, Elem(elementId).dj, Elem(elementId).n
  P6AddQ8HourglassStabilization Elem(elementId), Material(materialId).thickness, True
  If P3KmatIsUnsymmetric(Elem(elementId).kmat) Then Exit Function
  For gp = 0 To 3
    If Elem(elementId).P2LastSuccessfulSubsteps(gp) > substeps Then substeps = Elem(elementId).P2LastSuccessfulSubsteps(gp)
  Next gp
  FEMAppendRunLog "TANGENT", "ASSOCIATED_ELASTIC_CORRECTION", "element=" & CStr(elementId + 1) & ";material=" & CStr(materialId + 1) & ";substeps=" & CStr(substeps) & ";increment=" & CStr(CurrentIncrement) & ";iteration=" & CStr(CurrentIteration)
  P3TryAssociatedElasticCorrection = True
End Function

Private Function P3KmatIsUnsymmetric(ByRef kmat() As Double) As Boolean
  Dim i As Long, j As Long, gap As Double, scaleValue As Double
  ' Normalize by the whole element operator, not a nearly zero off-diagonal.
  ' Finite-difference roundoff in an associated tangent is not a flow asymmetry.
  For i = 0 To 15
    For j = 0 To 15
      If Abs(kmat(i, j)) > scaleValue Then scaleValue = Abs(kmat(i, j))
      If Abs(kmat(i, j) - kmat(j, i)) > gap Then gap = Abs(kmat(i, j) - kmat(j, i))
    Next j
  Next i
  If scaleValue < 1# Then scaleValue = 1#
  P3KmatIsUnsymmetric = (gap > 0.0000001 * scaleValue)
End Function

Private Sub P3WriteStageSnapshot()
  Dim outputMode As String
  If P3ReplayQuiet Then Exit Sub
  outputMode = UCase$(Trim$(P6ReadTextSetting("OUTPUT_STAGE_MODE", "FINAL")))
  If outputMode <> "ALL" Then Exit Sub
  P3PrepareOutputResidual
  GWWriteResults P3RunLogStageNo
  SaveDisp
  SaveStress
  FEMIncrementSave
End Sub

Private Function P3StageMaterialId(ByVal stageIndex As Long) As Long
  P3StageMaterialId = 0
  If stageIndex < 1 Or stageIndex > P3StageN Then Exit Function
  If IsNumeric(P3StageGroup(stageIndex)) Then P3StageMaterialId = CLng(val(P3StageGroup(stageIndex)))
End Function

Private Sub P3EnsureStateWorkspace()
  If lastDof >= 0 Then
    If P3StateWorkspaceDofN <> lastDof Then
      ReDim P3CommittedDisp(lastDof)
      ReDim P3BoundaryDisp(lastDof)
      ReDim P3FinalInternalForce(lastDof)
      P3StateWorkspaceDofN = lastDof
    End If
  End If
  If NumberOfElement >= 1 Then
    If P3StateWorkspaceElemN <> NumberOfElement Then
      ReDim P3CommittedPlasticStrain(0 To 3, 0 To 3, 0 To NumberOfElement - 1)
      ReDim P3CommittedPlasticMultiplier(0 To 3, 0 To NumberOfElement - 1)
      ReDim P3CommittedYieldFunction(0 To 3, 0 To NumberOfElement - 1)
      ReDim P3CommittedYielded(0 To 3, 0 To NumberOfElement - 1)
      ReDim P3CommittedPrincipalStress(0 To 2, 0 To 3, 0 To NumberOfElement - 1)
      ReDim P3CommittedSpmat(0 To 2, 0 To 15, 0 To 3, 0 To NumberOfElement - 1)
      ReDim P3CommittedDpmat(0 To 2, 0 To 2, 0 To 3, 0 To NumberOfElement - 1)
      ReDim P3CommittedSpmatValid(0 To 3, 0 To NumberOfElement - 1)
      ReDim P3ActivePlasticPoint(0 To 3, 0 To NumberOfElement - 1)
      P3StateWorkspaceElemN = NumberOfElement
    End If
  End If
End Sub

Private Sub P3EnsureSrmSnapWorkspace()
  If lastDof >= 0 Then
    If P3SrmSnapWorkspaceDofN <> lastDof Then
      ReDim P3SrmSnapTDisp(lastDof)
      ReDim P3SrmSnapUDisp(lastDof)
      ReDim P3SrmSnapCommittedDisp(lastDof)
      ReDim P3SrmSnapInternal(lastDof)
      ReDim P3SrmSnapNodeCond(lastDof)
      ReDim P3SrmSnapBoundaryDisp(lastDof)
      ReDim P3SrmSnapApplied(lastDof)
      ReDim P3SrmSnapSelfWeight(lastDof)
      ReDim P3SrmSnapLockedSelf(lastDof)
      ReDim P3SrmSnapLockedApplied(lastDof)
      P3SrmSnapWorkspaceDofN = lastDof
    End If
  End If
  If NumberOfElement >= 1 Then
    If P3SrmSnapWorkspaceElemN <> NumberOfElement Then
      ReDim P3SrmSnapStmat(0 To 16, 0 To 3, 0 To NumberOfElement - 1)
      ReDim P3SrmSnapMStmat(0 To 16, 0 To 3, 0 To NumberOfElement - 1)
      ReDim P3SrmSnapJointContact(0 To 2, 0 To NumberOfElement - 1)
      ReDim P3SrmSnapActive(0 To NumberOfElement - 1)
      P3SrmSnapWorkspaceElemN = NumberOfElement
    End If
  End If
End Sub

Private Sub P3InitializeTrialState()
  Dim i As Long, j As Long, k As Long, im As Long
  P3EnsureStateWorkspace
  P3ActivePlasticPointCount = 0
  P3CurrentElementZeroIncrement = False
  PlasticLogResetState
  P3TrialStateInitialized = True
  P3TrialStateValid = False
  P3PlasticStateChangeCount = 0
  P3CommittedBoundaryReady = False
  For i = 0 To lastDof
    P3BoundaryDisp(i) = Disp(i)
    P3CommittedDisp(i) = 0#
    TDisp(i) = 0#
    UDisp(i) = 0#
    Disp(i) = 0#
  Next i
  If NumberOfElement >= 1 Then
    If FEMMatZeroElemState() Then
      ReDim P3CommittedPlasticStrain(0 To 3, 0 To 3, 0 To NumberOfElement - 1)
      ReDim P3CommittedPlasticMultiplier(0 To 3, 0 To NumberOfElement - 1)
      ReDim P3CommittedYieldFunction(0 To 3, 0 To NumberOfElement - 1)
      ReDim P3CommittedYielded(0 To 3, 0 To NumberOfElement - 1)
      ReDim P3CommittedPrincipalStress(0 To 2, 0 To 3, 0 To NumberOfElement - 1)
      ReDim P3CommittedSpmat(0 To 2, 0 To 15, 0 To 3, 0 To NumberOfElement - 1)
      ReDim P3CommittedDpmat(0 To 2, 0 To 2, 0 To 3, 0 To NumberOfElement - 1)
      ReDim P3CommittedSpmatValid(0 To 3, 0 To NumberOfElement - 1)
      ReDim P3ActivePlasticPoint(0 To 3, 0 To NumberOfElement - 1)
      P3StateWorkspaceElemN = NumberOfElement
      For k = 0 To NumberOfElement - 1
        P3ResetElementElasticTangent k
      Next k
    Else
      For k = 0 To NumberOfElement - 1
        For im = 0 To 3
          For j = 0 To 16
            Elem(k).mStmat(j, im) = 0#
            Elem(k).Stmat(j, im) = 0#
          Next j
          For j = 0 To 3
            Elem(k).P2PlasticStrain(j, im) = 0#
            P3CommittedPlasticStrain(j, im, k) = 0#
            P3CommittedPlasticMultiplier(im, k) = 0#
            P3CommittedYieldFunction(im, k) = 0#
            P3CommittedYielded(im, k) = False
          Next j
          For j = 0 To 2
            Elem(k).P2PrincipalStress(j, im) = 0#
            P3CommittedPrincipalStress(j, im, k) = 0#
          Next j
          Elem(k).P2PlasticMultiplier(im) = 0#
          Elem(k).P2YieldFunction(im) = 0#
          Elem(k).P2Yielded(im) = False
          Elem(k).P2LastSuccessfulSubsteps(im) = 1
          Elem(k).P2EasySubstepStreak(im) = 0
          Elem(k).SpmatValid(im) = False
          P3CommittedSpmatValid(im, k) = False
          P3ActivePlasticPoint(im, k) = False
          For i = 0 To 2
            For j = 0 To 15
              P3CommittedSpmat(i, j, im, k) = 0#
            Next j
            For j = 0 To 2
              P3CommittedDpmat(i, j, im, k) = 0#
            Next j
          Next i
        Next im
        P3ResetElementElasticTangent k
      Next k
    End If
  End If
  P3InitElementActive
  P6FactorReady = False
  P3UseNonlinearResidual = False
  P3LastConvergedLoadFactor = 0#
  P3LastConvergedIncrement = 0
  P3SuccessfulIncrementCount = 0
  P3GlobalIterationCount = 0
  P3RetryCount = 0
  P3MaxTrialDisp = 0#
  P3MaxCorrection = 0#
  P3LastRelativeResidual = 0#
  P3MaxBoundaryDispError = 0#
  P3RelativeBoundaryDispError = 0#
  If P6MixedUP And P6PressureCount > 0 Then
    For i = 0 To P6PressureCount - 1
      P6Pressure(i) = 0#
      P6CommittedPressure(i) = 0#
      If P6PressureFixed(i) Then
        P6Pressure(i) = 0#
        P6CommittedPressure(i) = 0#
      End If
    Next i
  End If
  P3GravityCommitted = False
  If lastDof >= 0 Then
    ReDim P3LockedSelfWeight(lastDof)
    ReDim P3LockedApplied(lastDof)
  End If
  P3InitElementActive
  GWResetState
  If lastDof >= 0 Then
    If Not P3SupportCondReady Then
      P3CaptureSupportBoundary
    Else
      P3RestoreSupportBoundary
    End If
  End If
  If P3StageN <= 0 Then
    P3ApplyPrefixState
  Else
    P3HoldOrphanDofs
    P3AssembleSelfWeightOnly
  End If
End Sub

Private Sub P3CopyCommittedDispToTrial()
  Dim i As Long
  For i = 0 To lastDof
    TDisp(i) = P3CommittedDisp(i)
    UDisp(i) = P3CommittedDisp(i)
  Next i
  If P6MixedUP And P6PressureCount > 0 Then
    For i = 0 To P6PressureCount - 1
      P6Pressure(i) = P6CommittedPressure(i)
    Next i
  End If
End Sub

Private Sub P3RestoreCommittedMaterialState(Optional ByVal invalidateFactor As Boolean = True)
  Dim i As Long, j As Long, k As Long, im As Long
  Dim trialActive As Boolean, committedActive As Boolean, historyYielded As Boolean
  If FEMNativeRestoreState() Then GoTo StateCopyDone
  For k = 0 To NumberOfElement - 1
    For im = 0 To 3
      For i = 0 To 16
        Elem(k).Stmat(i, im) = Elem(k).mStmat(i, im)
      Next i
      For i = 0 To 3
        Elem(k).P2PlasticStrain(i, im) = P3CommittedPlasticStrain(i, im, k)
      Next i
      Elem(k).P2PlasticMultiplier(im) = P3CommittedPlasticMultiplier(im, k)
      Elem(k).P2YieldFunction(im) = P3CommittedYieldFunction(im, k)
      historyYielded = P3CommittedYielded(im, k)
      Elem(k).P2Yielded(im) = historyYielded
      For j = 0 To 2
        Elem(k).P2PrincipalStress(j, im) = P3CommittedPrincipalStress(j, im, k)
      Next j
      trialActive = P3ActivePlasticPoint(im, k)
      committedActive = P3IsElementActive(k) And historyYielded
      If trialActive And Not committedActive Then P3ActivePlasticPointCount = P3ActivePlasticPointCount - 1
      If Not trialActive And committedActive Then P3ActivePlasticPointCount = P3ActivePlasticPointCount + 1
      P3ActivePlasticPoint(im, k) = committedActive
      Elem(k).SpmatValid(im) = P3CommittedSpmatValid(im, k)
      For i = 0 To 2
        For j = 0 To 15
          Elem(k).Spmat(i, j, im) = P3CommittedSpmat(i, j, im, k)
        Next j
        For j = 0 To 2
          Elem(k).Dpmat(i, j, im) = P3CommittedDpmat(i, j, im, k)
        Next j
      Next i
    Next im
  Next k
StateCopyDone:
  FEMGroundRestore
  ' Restoring Spmat does not restore kmat. Mark every element whose kmat is not
  ' guaranteed to already match the restored purely elastic state.
  ' Keep factor reuse independent: invalidateFactor=False still permits the
  ' deliberately reused modified-Newton factor until its normal rebuild.
  P3MarkRestoredTangentDirty
  mRestoredDirtyFlag = True
  If P6MixedUP And P6PressureCount > 0 Then
    For k = 0 To P6PressureCount - 1
      P6Pressure(k) = P6CommittedPressure(k)
    Next k
  End If
  P3TrialStateValid = False
  If invalidateFactor Then
    P6FactorReady = False
    P3RequestTangentRebuild "CUTBACK"
    P3AfterCutback = True
  End If
End Sub

Public Sub P3InvalidateElasticKmatCache()
  mElasticKmatGen = mElasticKmatGen + 1
  If mElasticKmatGen <= 0 Then mElasticKmatGen = 1
  mElasticKmatReady = False
  mApexElasticReady = False: mApexElasticGateReady = False
  Erase mApexElasticK: Erase mApexElasticKey: Erase mApexElasticValid
  mLastTangentApplyHg = 0
  P6InvalidateAllKmatMetrics
End Sub


' The optional operand cache is restricted to fixed-geometry, constant-E MC
' stages. It cannot reuse a plastic, hourglass or assembled correction matrix.
Private Function P3ApexElasticCacheAllowed(ByVal materialIndex As Long) As Boolean
  Dim stageIndex As Long, kindText As String, need As Double, budget As Double
  If P6ReadSetting("APEX_ELASTIC_CACHE", 0#) <> 1# Then Exit Function
  If FEMDeformationMode() Or FSActive Or P6MixedUP Or P6ConsolActive Then Exit Function
  If Material(materialIndex).kind <> "SOIL" Or FEMGroundHasMaterial(materialIndex) Then Exit Function
  If mApexElasticReady Then
    If mApexElasticN <> NumberOfElement Or mApexElasticHgGen <> P6HgShapeGeneration Then
      mApexElasticReady = False: mApexElasticGateReady = False
    End If
  End If
  If Not mApexElasticGateReady Then
    mApexElasticGateReady = True: mApexElasticGateOK = False
    For stageIndex = 1 To P3StageN
      If P3StageOn(stageIndex) Then
        kindText = P3StageKind(stageIndex)
        Select Case kindText
          Case "GRAVITY", "APPLY", "LOAD", "SRM", "WATER"
          Case Else: Exit Function
        End Select
      End If
    Next stageIndex
    need = CDbl(NumberOfElement) * 2082# + 256#
    budget = P6ReadSetting("SOLVER_MEMORY_LIMIT_MB", 512#) * 1048576# * 0.25
    If budget > 134217728# Then budget = 134217728#
    If need <= 0# Or need > budget Then Exit Function
    mApexElasticGateOK = True
  End If
  If Not mApexElasticGateOK Then Exit Function
  If Not mApexElasticReady Then
    On Error GoTo NoCache
    ReDim mApexElasticK(0 To 15, 0 To 15, 0 To NumberOfElement - 1)
    ReDim mApexElasticKey(0 To 3, 0 To NumberOfElement - 1)
    ReDim mApexElasticValid(0 To NumberOfElement - 1)
    mApexElasticN = NumberOfElement: mApexElasticHgGen = P6HgShapeGeneration
    mApexElasticReady = True
    P6SolverEvent "APEX_ELASTIC_CACHE_READY", "elements=" & CStr(NumberOfElement) & ";bytes=" & CStr(CDbl(NumberOfElement) * 2082# + 256#) & ";elastic_operand_only=True"
  End If
  P3ApexElasticCacheAllowed = True
  Exit Function
NoCache:
  If Err.number = 18 Then Err.Raise 18
  mApexElasticReady = False: mApexElasticGateOK = False
  Erase mApexElasticK: Erase mApexElasticKey: Erase mApexElasticValid
  Err.Clear
End Function

Private Sub P3AddApexElasticCorrection(ByVal elementId As Long, ByVal ratio As Double, ByRef scratch() As Double, ByRef dummyWeight As Double)
  Dim materialIndex As Long, i As Long, j As Long, useCache As Boolean, rebuild As Boolean
  materialIndex = Elem(elementId).MatNo
  useCache = P3ApexElasticCacheAllowed(materialIndex)
  rebuild = True
  If useCache Then
    rebuild = Not mApexElasticValid(elementId)
    If Not rebuild Then
      rebuild = (mApexElasticKey(0, elementId) <> Material(materialIndex).ElasticD00 Or _
        mApexElasticKey(1, elementId) <> Material(materialIndex).ElasticD01 Or _
        mApexElasticKey(2, elementId) <> Material(materialIndex).ElasticD22 Or _
        mApexElasticKey(3, elementId) <> Material(materialIndex).thickness)
    End If
  End If
  If rebuild Then
    SetElmStiffness Material(materialIndex).thickness, Material(materialIndex).weight, Elem(elementId).bMat, Elem(elementId).Smat, scratch, dummyWeight, Elem(elementId).dj, Elem(elementId).n
    If useCache Then
      For i = 0 To 15: For j = 0 To 15
        mApexElasticK(i, j, elementId) = scratch(i, j)
      Next j: Next i
      mApexElasticKey(0, elementId) = Material(materialIndex).ElasticD00
      mApexElasticKey(1, elementId) = Material(materialIndex).ElasticD01
      mApexElasticKey(2, elementId) = Material(materialIndex).ElasticD22
      mApexElasticKey(3, elementId) = Material(materialIndex).thickness
      mApexElasticValid(elementId) = True
      mApexElasticBuilds = mApexElasticBuilds + 1#
    End If
  Else
    mApexElasticHits = mApexElasticHits + 1#
  End If
  ' Keep the original i/j order and Double multiply/add on every iteration.
  For i = 0 To 15: For j = 0 To 15
    If useCache Then
      Elem(elementId).kmat(i, j) = Elem(elementId).kmat(i, j) + ratio * mApexElasticK(i, j, elementId)
    Else
      Elem(elementId).kmat(i, j) = Elem(elementId).kmat(i, j) + ratio * scratch(i, j)
    End If
  Next j: Next i
End Sub

Public Function P3ApexElasticCacheMetrics() As Variant
  P3ApexElasticCacheMetrics = Array(mApexElasticReady, mApexElasticBuilds, mApexElasticHits, mApexElasticN, mApexElasticHgGen)
End Function

Private Sub P3EnsureElasticKmatCache()
  If NumberOfElement < 1 Then Exit Sub
  If mElasticKmatGen <= 0 Then mElasticKmatGen = 1
  If mElasticKmatReady Then
    If mElasticKmatHgGen = P6HgShapeGeneration Then
      If UBound(mElemKmatElasticGen) >= NumberOfElement - 1 Then Exit Sub
    End If
  End If
  ReDim mElemKmatElasticGen(0 To NumberOfElement - 1)
  ReDim mElemKmatElasticHg(0 To NumberOfElement - 1)
  mElasticKmatHgGen = P6HgShapeGeneration
  mElasticKmatReady = True
End Sub

Public Sub P3MarkElemElasticKmat(ByVal elementId As Long, ByVal withHg As Boolean)
  If elementId < 0 Or elementId >= NumberOfElement Then Exit Sub
  P3EnsureElasticKmatCache
  mElemKmatElasticGen(elementId) = mElasticKmatGen
  If withHg Then mElemKmatElasticHg(elementId) = 2 Else mElemKmatElasticHg(elementId) = 1
End Sub

Public Sub P3ClearElemElasticKmat(ByVal elementId As Long)
  P6InvalidateElemKmatMetric elementId
  If Not mElasticKmatReady Then Exit Sub
  If elementId < 0 Or elementId > UBound(mElemKmatElasticHg) Then Exit Sub
  mElemKmatElasticHg(elementId) = 0
End Sub

Private Sub P3MarkRestoredTangentDirty()
  Dim k As Long, im As Long, wantHg As Integer, anyYielded As Boolean
  If NumberOfElement < 1 Then Exit Sub
  If Not mElasticKmatReady Or mElasticKmatHgGen <> P6HgShapeGeneration Or FEMGroundActive Then
    P3MarkAllTangentDirty
    Exit Sub
  End If
  If UBound(mElemKmatElasticGen) < NumberOfElement - 1 Then
    P3MarkAllTangentDirty
    Exit Sub
  End If
  If Not (P3SrmEnabled And Not P3IncoElasticCorrection) Then wantHg = 2 Else wantHg = 1
  If FEMMatMarkRestoredDirty(mElemKmatElasticGen, mElemKmatElasticHg, mElasticKmatGen, wantHg) Then Exit Sub
  For k = 0 To NumberOfElement - 1
    If Elem(k).IsJoint Then
      Elem(k).TangentDirty = True
    ElseIf mElemKmatElasticGen(k) <> mElasticKmatGen Or mElemKmatElasticHg(k) <> wantHg Then
      Elem(k).TangentDirty = True
    Else
      anyYielded = False
      For im = 0 To 3
        If Elem(k).P2Yielded(im) Then anyYielded = True: Exit For
      Next im
      If anyYielded Then Elem(k).TangentDirty = True
    End If
  Next k
End Sub

Public Sub P3MarkAllTangentDirty()
  Dim k As Long
  If NumberOfElement < 1 Then Exit Sub
  On Error GoTo MarkSkip
  For k = 0 To NumberOfElement - 1
    Elem(k).TangentDirty = True
  Next k
  mRestoredDirtyFlag = False
  Exit Sub
MarkSkip:
  Err.Clear
End Sub

Public Sub P3DecaySubstepHint(ByVal elementId As Long, ByVal gaussId As Long)
  Dim lastHint As Long
  If elementId < 0 Or elementId >= NumberOfElement Then Exit Sub
  If gaussId < 0 Or gaussId > 3 Then Exit Sub
  lastHint = Elem(elementId).P2LastSuccessfulSubsteps(gaussId)
  If lastHint <= 1 Then
    Elem(elementId).P2LastSuccessfulSubsteps(gaussId) = 1
    Elem(elementId).P2EasySubstepStreak(gaussId) = 0
    Exit Sub
  End If
  Elem(elementId).P2EasySubstepStreak(gaussId) = Elem(elementId).P2EasySubstepStreak(gaussId) + 1
  If Elem(elementId).P2EasySubstepStreak(gaussId) >= 8 Then
    lastHint = lastHint \ 2
    If lastHint < 1 Then lastHint = 1
    Elem(elementId).P2LastSuccessfulSubsteps(gaussId) = lastHint
    Elem(elementId).P2EasySubstepStreak(gaussId) = 0
  End If
End Sub

Public Sub P3RememberSubstepHint(ByVal elementId As Long, ByVal gaussId As Long, ByVal usedSteps As Long)
  Dim lastHint As Long
  If elementId < 0 Or elementId >= NumberOfElement Then Exit Sub
  If gaussId < 0 Or gaussId > 3 Then Exit Sub
  If usedSteps < 1 Then usedSteps = 1
  lastHint = Elem(elementId).P2LastSuccessfulSubsteps(gaussId)
  If lastHint < 1 Then lastHint = 1
  If usedSteps > lastHint Then
    Elem(elementId).P2LastSuccessfulSubsteps(gaussId) = usedSteps
    Elem(elementId).P2EasySubstepStreak(gaussId) = 0
    Exit Sub
  End If
  Elem(elementId).P2EasySubstepStreak(gaussId) = Elem(elementId).P2EasySubstepStreak(gaussId) + 1
  If Elem(elementId).P2EasySubstepStreak(gaussId) >= 2 Then
    If lastHint > 1 Then
      lastHint = lastHint \ 2
      If lastHint < 1 Then lastHint = 1
      Elem(elementId).P2LastSuccessfulSubsteps(gaussId) = lastHint
    End If
    Elem(elementId).P2EasySubstepStreak(gaussId) = 0
  End If
End Sub

Public Sub P3RecountActivePlasticPoints()
  Dim k As Long, im As Long
  P3ActivePlasticPointCount = 0
  If NumberOfElement < 1 Then Exit Sub
  On Error GoTo RecountSkip
  If UBound(P3ActivePlasticPoint, 2) < NumberOfElement - 1 Then Exit Sub
  For k = 0 To NumberOfElement - 1
    For im = 0 To 3
      If P3IsElementActive(k) And Elem(k).P2Yielded(im) Then
        P3ActivePlasticPoint(im, k) = True
        P3ActivePlasticPointCount = P3ActivePlasticPointCount + 1
      Else
        P3ActivePlasticPoint(im, k) = False
      End If
    Next im
  Next k
  Exit Sub
RecountSkip:
  Err.Clear
End Sub

Private Function P3MaterialFailureIsFatal() As Boolean
  Dim code As Long
  P3MaterialFailureIsFatal = True
  If ResultStatus <> RESULT_MATERIAL_ERROR Then Exit Function
  code = AnalysisErrorNumber - vbObjectError
  If code = P2_FAILURE_NOT_CONVERGED Or code = P2_FAILURE_DENOMINATOR Then
    P3MaterialFailureIsFatal = False
  End If
End Function

Public Sub P3CommitMaterialState()
  Dim i As Long, j As Long, k As Long, im As Long
  Dim wasActive As Boolean, isActive As Boolean, historyYielded As Boolean
  GWCommit
  If FEMNativeCommitState() Then GoTo CommitCopyDone
  For k = 0 To NumberOfElement - 1
    For im = 0 To 3
      For i = 0 To 16
        Elem(k).mStmat(i, im) = Elem(k).Stmat(i, im)
      Next i
      historyYielded = Elem(k).P2Yielded(im)
      wasActive = P3ActivePlasticPoint(im, k)
      isActive = P3IsElementActive(k) And historyYielded
      If isActive And Not wasActive Then P3ActivePlasticPointCount = P3ActivePlasticPointCount + 1
      If wasActive And Not isActive Then P3ActivePlasticPointCount = P3ActivePlasticPointCount - 1
      P3ActivePlasticPoint(im, k) = isActive
      For i = 0 To 3
        P3CommittedPlasticStrain(i, im, k) = Elem(k).P2PlasticStrain(i, im)
      Next i
      P3CommittedPlasticMultiplier(im, k) = Elem(k).P2PlasticMultiplier(im)
      P3CommittedYieldFunction(im, k) = Elem(k).P2YieldFunction(im)
      P3CommittedYielded(im, k) = historyYielded
      For j = 0 To 2
        P3CommittedPrincipalStress(j, im, k) = Elem(k).P2PrincipalStress(j, im)
      Next j
      P3CommittedSpmatValid(im, k) = Elem(k).SpmatValid(im)
      For i = 0 To 2
        For j = 0 To 15
          P3CommittedSpmat(i, j, im, k) = Elem(k).Spmat(i, j, im)
        Next j
        For j = 0 To 2
          P3CommittedDpmat(i, j, im, k) = Elem(k).Dpmat(i, j, im)
        Next j
      Next i
    Next im
  Next k
CommitCopyDone:
  If P6MixedUP And P6PressureCount > 0 Then
    For k = 0 To P6PressureCount - 1
      P6CommittedPressure(k) = P6Pressure(k)
    Next k
  End If
  FEMGroundCommit
End Sub

Private Function P3EvaluateTrialState(ByRef incrementBase() As Double, ByRef internalForce() As Double) As Boolean
  Dim i As Long, j As Long, k As Long, materialIndex As Long
  Dim t0 As Double
  Dim nativeOn As Boolean, nativeNext As Long, nativeFlags As Long, matPassStarted As Boolean
  t0 = Timer
  P3EvaluateTrialState = False
  P3TrialStateValid = False
  P3PlasticStateChangeCount = 0
  For i = 0 To lastDof
    iNForce(i) = 0#
  Next i
  ' Native material/force kernel (FEMNativeMat): evaluates runs of elements in
  ' order and stops at the first element it does not handle, which the
  ' unchanged VBA code below evaluates. Force sums keep the element order.
  nativeOn = FEMMatEvaluationAvailable()
  If nativeOn Then
    FEMMatBeginEvalPass
    If CurrentIncrement >= 0 Then nativeFlags = 1
    If P3TrialStateInitialized Then nativeFlags = nativeFlags Or 2
    If P3SrmEnabled Then nativeFlags = nativeFlags Or 4
  End If
  nativeNext = 0
  For k = 0 To NumberOfElement - 1
    If nativeOn Then
      If k >= nativeNext Then
        nativeNext = FEMMatEval(k, incrementBase, nativeFlags, matPassStarted)
        matPassStarted = True
        If nativeNext > k Then
          k = nativeNext - 1
          GoTo NextEvalElement
        End If
        nativeNext = k + 1
      End If
    End If
    If Not P3IsElementActive(k) Then GoTo NextEvalElement
    materialIndex = Elem(k).MatNo
    FailureElement = k
    If Elem(k).IsJoint Then
      P3JointEval k, True
      GoTo NextEvalElement
    End If
    With Elem(k)
      P3CurrentElementZeroIncrement = True
      For j = 0 To 15
        If .elnode(j) < 0 Then GoTo NextEvalDof
        .u(j) = TDisp(.elnode(j)) - incrementBase(.elnode(j))
        If Abs(.u(j)) > 1E-30 Then P3CurrentElementZeroIncrement = False
NextEvalDof:
      Next j
      If Not Nrf(.Smat, .Spmat, .u, .Stmat, .mStmat, Material(materialIndex).fai, Material(materialIndex).cohesion, Material(materialIndex).psai, Material(materialIndex).young, Material(materialIndex).Poisson, .Dmat, .Dpmat, .bMat, materialIndex) Then
        P6ProfEvalCount = P6ProfEvalCount + 1
        P6ProfEvalMs = P6ProfEvalMs + P6ElapsedMs(t0)
        Exit Function
      End If
      CalcForce .ElNo, .bMat, .dj, .Stmat
    End With
NextEvalElement:
  Next k
  P3CurrentElementZeroIncrement = False
  If P6MixedUP Then P6AddPressureToInternalForce
  FSForceCorrection iNForce
  FaceSupportAddForce iNForce
  For i = 0 To lastDof
    internalForce(i) = iNForce(i)
  Next i
  P6ProfEvalCount = P6ProfEvalCount + 1
  P6ProfEvalMs = P6ProfEvalMs + P6ElapsedMs(t0)
  P3TrialStateValid = True
  P3EvaluateTrialState = True
End Function

Private Sub P3BuildTargetForce(ByVal selfWeightFactor As Double, ByVal appliedFactor As Double, ByRef targetForce() As Double)
  Dim i As Long
  For i = 0 To lastDof
    targetForce(i) = P3LockedSelfWeight(i) + (P3SelfWeightForce(i) - P3LockedSelfWeight(i)) * selfWeightFactor _
                   + P3LockedApplied(i) + (P3AppliedForce(i) - P3LockedApplied(i)) * appliedFactor
  Next i
End Sub

Private Sub P3UpdateResidualMetrics(ByRef targetForce() As Double, ByRef internalForce() As Double)
  P3AccumulateResidualMetrics targetForce, internalForce, False
End Sub

Private Sub P3UpdateResidualNormOnly(ByRef targetForce() As Double, ByRef internalForce() As Double)
  P3AccumulateResidualMetrics targetForce, internalForce, True
End Sub

Private Sub P3AccumulateResidualMetrics(ByRef targetForce() As Double, ByRef internalForce() As Double, ByVal lite As Boolean)
  Dim i As Long, residualValue As Double, residualSquare As Double, forceSquare As Double, internalSquare As Double
  Dim energyValue As Double, energyScale As Double, dispScale As Double, maxAbsDisp As Double
  Dim pressureIndex As Long, displacementForceSquare As Double, displacementDriven As Boolean
  Dim kOut(0 To 9) As Double
  ResidualNormFull = 0#: ResidualNormFree = 0#: ForceNormFree = 0#: MaxAbsResidualFree = 0#
  If Not lite Then
    P6ReactionSumX = 0#: P6ReactionSumY = 0#
    P6EnsureReactionWorkspace
  End If
  If Not P6MixedUP Then
    If FEMKernResidual(internalForce, targetForce, lite, P3ForceRef, kOut) Then
      ResidualNormFull = kOut(0): ResidualNormFree = kOut(1): ForceNormFree = kOut(2): MaxAbsResidualFree = kOut(3)
      P3InternalNormFree = kOut(4): maxAbsDisp = kOut(5): displacementForceSquare = kOut(6)
      If Not lite Then P6ReactionSumX = kOut(7): P6ReactionSumY = kOut(8): energyValue = kOut(9)
      GoTo ResidualTail
    End If
  End If
  For i = 0 To lastDof
    residualValue = internalForce(i) - targetForce(i)
    If Not lite Then Reaction(i) = residualValue
    If Abs(residualValue) > ResidualNormFull Then ResidualNormFull = Abs(residualValue)
    If NodeCond(i) = 0 Then
      residualSquare = residualSquare + residualValue * residualValue
      forceSquare = forceSquare + targetForce(i) * targetForce(i)
      internalSquare = internalSquare + internalForce(i) * internalForce(i)
      If Abs(residualValue) > MaxAbsResidualFree Then MaxAbsResidualFree = Abs(residualValue)
      If Abs(TDisp(i)) > maxAbsDisp Then maxAbsDisp = Abs(TDisp(i))
    Else
      ' With no force loading, prescribed-displacement reactions provide the
      ' physical force scale. A fixed 1E-12 scale amplifies roundoff residuals.
      If P3ForceRef <= 0.000000000001 Then
        displacementDriven = (Abs(P3BoundaryDisp(i)) > 1E-30)
        If Not displacementDriven And P3StageStartDispReady Then
          displacementDriven = (Abs(P3StageStartDisp(i)) > 1E-30)
        End If
        If displacementDriven Then displacementForceSquare = displacementForceSquare + internalForce(i) * internalForce(i)
      End If
      If Not lite Then
      If i Mod 2 = 0 Then
        P6ReactionSumX = P6ReactionSumX + residualValue
      Else
        P6ReactionSumY = P6ReactionSumY + residualValue
      End If
      End If
    End If
    If Not lite Then energyValue = energyValue + TDisp(i) * residualValue
  Next i
  If P6MixedUP Then
    P6ComputePressureResidual
    For pressureIndex = 0 To P6PressureCount - 1
      If Not P6PressureFixed(pressureIndex) Then
        residualValue = P6PressureResidual(pressureIndex)
        residualSquare = residualSquare + residualValue * residualValue
        If Abs(residualValue) > MaxAbsResidualFree Then MaxAbsResidualFree = Abs(residualValue)
      End If
    Next pressureIndex
  End If
  ResidualNormFree = Sqr(residualSquare)
  ForceNormFree = Sqr(forceSquare)
  P3InternalNormFree = Sqr(internalSquare)
ResidualTail:
  If maxAbsDisp > P3MaxTrialDisp Then P3MaxTrialDisp = maxAbsDisp
  energyScale = ForceNormFree
  If P3InternalNormFree > energyScale Then energyScale = P3InternalNormFree
  If P3ForceRef > energyScale Then energyScale = P3ForceRef
  If displacementForceSquare > energyScale * energyScale Then energyScale = Sqr(displacementForceSquare)
  If energyScale < 0.000000000001 Then energyScale = 0.000000000001
  RelativeResidualFree = ResidualNormFree / energyScale
  dispScale = maxAbsDisp
  If dispScale < P3DispRef Then dispScale = P3DispRef
  If dispScale < 0.000000000001 Then dispScale = 0.000000000001
  If lite Then
    EnergyError = 0#
  Else
    EnergyError = Abs(energyValue) / (energyScale * dispScale)
  End If
  P3LastRelativeResidual = RelativeResidualFree
End Sub

Private Sub P3ApplyCorrection(ByRef correctionRatio As Double)
  Dim i As Long, correctionNorm As Double, totalNorm As Double
  correctionNorm = 0#: totalNorm = 0#
  For i = 0 To lastDof
    TDisp(i) = TDisp(i) + Disp(i)
    UDisp(i) = TDisp(i)
    If NodeCond(i) = 0 Then
      If Abs(Disp(i)) > correctionNorm Then correctionNorm = Abs(Disp(i))
      If Abs(TDisp(i)) > totalNorm Then totalNorm = Abs(TDisp(i))
    End If
  Next i
  If totalNorm < P3DispRef Then
    If P3DispRef < 0.000000000001 Then
      correctionRatio = correctionNorm
    Else
      correctionRatio = correctionNorm / P3DispRef
    End If
  Else
    correctionRatio = correctionNorm / totalNorm
  End If
End Sub

Private Function P3HasNonzeroPrescribedDisp() As Boolean
  Dim i As Long, prescribedSquare As Double
  prescribedSquare = 0#
  For i = 0 To lastDof
    If NodeCond(i) <> 0 Then prescribedSquare = prescribedSquare + P3BoundaryDisp(i) * P3BoundaryDisp(i)
  Next i
  P3HasNonzeroPrescribedDisp = (prescribedSquare > 1E-30)
End Function

Private Function P3VectorHasChange(ByRef oldVec() As Double, ByRef newVec() As Double) As Boolean
  Dim i As Long, oldOk As Boolean, newOk As Boolean
  P3VectorHasChange = False
  If lastDof < 0 Then Exit Function
  On Error Resume Next
  oldOk = (UBound(oldVec) >= lastDof)
  If Err.number <> 0 Then oldOk = False
  Err.Clear
  newOk = (UBound(newVec) >= lastDof)
  If Err.number <> 0 Then newOk = False
  On Error GoTo 0
  If Not newOk Then Exit Function
  If Not oldOk Then
    For i = 0 To lastDof
      If Abs(newVec(i)) > 1E-30 Then
        P3VectorHasChange = True
        Exit Function
      End If
    Next i
    Exit Function
  End If
  For i = 0 To lastDof
    If Abs(newVec(i) - oldVec(i)) > 1E-30 Then
      P3VectorHasChange = True
      Exit Function
    End If
  Next i
End Function

Private Function P3PrescribedBoundaryChanged() As Boolean
  Dim i As Long
  P3PrescribedBoundaryChanged = False
  If lastDof < 0 Then Exit Function
  If Not P3CommittedBoundaryReady Then
    If Not P3SupportCondReady Then
      P3PrescribedBoundaryChanged = P3HasNonzeroPrescribedDisp()
      Exit Function
    End If
    For i = 0 To lastDof
      If NodeCond(i) <> P3SupportNodeCond(i) Then
        P3PrescribedBoundaryChanged = True
        Exit Function
      End If
      If NodeCond(i) <> 0 Then
        If Abs(P3BoundaryDisp(i) - P3SupportBoundaryDisp(i)) > 1E-30 Then
          P3PrescribedBoundaryChanged = True
          Exit Function
        End If
      End If
    Next i
    Exit Function
  End If
  For i = 0 To lastDof
    If NodeCond(i) <> P3CommittedNodeCond(i) Then
      P3PrescribedBoundaryChanged = True
      Exit Function
    End If
    If NodeCond(i) <> 0 Then
      If Abs(P3BoundaryDisp(i) - P3CommittedBoundaryDisp(i)) > 1E-30 Then
        P3PrescribedBoundaryChanged = True
        Exit Function
      End If
    End If
  Next i
End Function

Private Function P3TargetBoundaryDisp(ByVal dofId As Long, ByVal targetFactor As Double) As Double
  Dim startDisp As Double
  If NodeCond(dofId) = 0 Then
    P3TargetBoundaryDisp = 0#
    Exit Function
  End If
  startDisp = 0#
  If P3StageStartDispReady Then
    If dofId >= LBound(P3StageStartDisp) And dofId <= UBound(P3StageStartDisp) Then
      startDisp = P3StageStartDisp(dofId)
    End If
  ElseIf P3CommittedBoundaryReady Then
    If P3CommittedNodeCond(dofId) <> 0 Then startDisp = P3CommittedBoundaryDisp(dofId)
  End If
  P3TargetBoundaryDisp = startDisp + (P3BoundaryDisp(dofId) - startDisp) * targetFactor
End Function

Private Sub P3CaptureStageStartDisp()
  Dim i As Long
  P3StageStartDispReady = False
  If lastDof < 0 Then Exit Sub
  ReDim P3StageStartDisp(lastDof)
  On Error Resume Next
  If UBound(P3CommittedDisp) >= lastDof Then
    For i = 0 To lastDof
      P3StageStartDisp(i) = P3CommittedDisp(i)
    Next i
  Else
    For i = 0 To lastDof
      P3StageStartDisp(i) = TDisp(i)
    Next i
  End If
  On Error GoTo 0
  P3StageStartDispReady = True
End Sub

' Incremental BC factor for this stage. Always the stage target (not delta from previous), so GRAVITY then DISP stays correct.
Private Function P3PrescribedFactor(ByVal stageId As Long, ByVal targetFactor As Double) As Double
  P3PrescribedFactor = targetFactor
End Function

Private Sub P3UpdateBoundaryDispError(ByVal prescribedFactor As Double)
  Dim i As Long, errValue As Double, scaleValue As Double, targetDisp As Double
  P3MaxBoundaryDispError = 0#
  scaleValue = 0#
  For i = 0 To lastDof
    If NodeCond(i) <> 0 Then
      targetDisp = P3TargetBoundaryDisp(i, prescribedFactor)
      errValue = Abs(TDisp(i) - targetDisp)
      If errValue > P3MaxBoundaryDispError Then P3MaxBoundaryDispError = errValue
      If Abs(targetDisp) > scaleValue Then scaleValue = Abs(targetDisp)
    End If
  Next i
  If scaleValue < P3DispRef Then scaleValue = P3DispRef
  If scaleValue < 0.000000000001 Then scaleValue = 0.000000000001
  P3RelativeBoundaryDispError = P3MaxBoundaryDispError / scaleValue
End Sub

Private Function P3BoundaryDispSatisfied() As Boolean
  P3BoundaryDispSatisfied = (P3RelativeBoundaryDispError <= P3_BOUNDARY_DISP_TOLERANCE) Or (P3MaxBoundaryDispError <= 0.000000000001)
End Function

Private Function P3ApplyLineSearch(ByRef incrementBase() As Double, ByRef targetForce() As Double, ByRef internalForce() As Double, ByRef correctionRatio As Double, ByVal residualBefore As Double, Optional ByVal requestedSearchLimit As Long = 0) As Boolean
  Dim i As Long, tryCount As Long
  Dim alpha As Double, bestAlpha As Double, bestRes As Double
  Dim trialCorr As Double
  Dim potentialBefore As Double, potentialTrial As Double, potentialSlope As Double
  Dim potentialOn As Boolean, residualAccepted As Boolean, correctionAccepted As Boolean
  P3ApplyLineSearch = False
  P3LineSearchRetryCorrection = False
  mLineSearchFailure = "": mLineSearchTries = 0: mLineSearchMaterialRejects = 0: mLineSearchBestQ = -1#
  If lastDof < 0 Then
    mLineSearchFailure = "LINESEARCH_NO_DOF"
    Exit Function
  End If
  If P3LineSearchSavedN <> lastDof Then
    ReDim P3LineSearchSavedT(lastDof)
    P3LineSearchSavedN = lastDof
  End If
  For i = 0 To lastDof
    P3LineSearchSavedT(i) = TDisp(i)
  Next i
  potentialOn = P3IncrementPotential(incrementBase, targetForce, potentialBefore)
  If potentialOn Then
    For i = 0 To lastDof
      If NodeCond(i) = 0 Then potentialSlope = potentialSlope + (internalForce(i) - targetForce(i)) * Disp(i)
    Next i
    If potentialSlope >= 0# Then potentialOn = False
  End If
  Dim searchLimit As Long
  searchLimit = P3_LINESEARCH_MAX
  If P3FlowPolicyIsInconsistent() Then searchLimit = P3_INCO_LINESEARCH_MAX
  If requestedSearchLimit > 0 Then searchLimit = requestedSearchLimit
  alpha = 1#
  bestAlpha = -1#
  bestRes = 1E+308
  For tryCount = 1 To searchLimit
    mLineSearchTries = tryCount
    P6LsNoteTry
    For i = 0 To lastDof
      If NodeCond(i) <> 0 Then
        TDisp(i) = P3LineSearchSavedT(i) + Disp(i)
      Else
        TDisp(i) = P3LineSearchSavedT(i) + alpha * Disp(i)
      End If
      UDisp(i) = TDisp(i)
    Next i
    If Not P3EvaluateTrialState(incrementBase, internalForce) Then
      mLineSearchMaterialRejects = mLineSearchMaterialRejects + 1
      If P3MaterialFailureIsFatal() Then
        mLineSearchFailure = "LINESEARCH_MATERIAL_FATAL"
        For i = 0 To lastDof
          TDisp(i) = P3LineSearchSavedT(i)
          UDisp(i) = P3LineSearchSavedT(i)
        Next i
        P3RestoreCommittedMaterialState False
        Exit Function
      End If
      P3RestoreCommittedMaterialState False
      P3ClearTransientFailure
      alpha = 0.5 * alpha
      P3RequestTangentRebuild "LINESEARCH_CUT"
      P3LineSearchCuts = P3LineSearchCuts + 1
      GoTo NextLineSearchAlpha
    End If
    P3UpdateResidualNormOnly targetForce, internalForce
    If ResidualNormFree < bestRes Then
      bestRes = ResidualNormFree
      If residualBefore > 0# Then mLineSearchBestQ = bestRes / residualBefore
      bestAlpha = alpha
    End If
    residualAccepted = False
    If residualBefore <= 0# Or ResidualNormFree <= residualBefore * (1# - 0.0001 * alpha) Or RelativeResidualFree <= P3_ENGINEERING_RESIDUAL * 0.1 Then
      residualAccepted = True
    End If
    correctionAccepted = residualAccepted
    If potentialOn Then
      correctionAccepted = False
      If P3IncrementPotential(incrementBase, targetForce, potentialTrial) Then
        correctionAccepted = (potentialTrial <= potentialBefore + 0.0001 * alpha * potentialSlope)
        If correctionAccepted Then
          ' Match the event stream: no initial state, rejected directions or duplicate recovery events.
          If mP7Collect And mP7HistoryCount < 19 Then
            mP7HistoryCount = mP7HistoryCount + 1
            mP7History(mP7HistoryCount) = RelativeResidualFree
          End If
          P6SolverEvent "INCREMENT_POTENTIAL_DESCENT", "alpha=" & CStr(alpha) & ";dpotential=" & CStr(potentialTrial - potentialBefore) & ";slope=" & CStr(potentialSlope) & ";relative_residual=" & CStr(RelativeResidualFree)
        End If
      End If
    End If
    If correctionAccepted Then
      P3UpdateResidualMetrics targetForce, internalForce
      trialCorr = 0#
      P3ApplyCorrectionRatioFromDir alpha, P3LineSearchSavedT, trialCorr
      correctionRatio = trialCorr
      If alpha < 0.999 Then
        P3AcceptDampedLineSearch alpha, residualBefore
        P3LineSearchCuts = P3LineSearchCuts + 1
      Else
        P6LsNoteAccept alpha, False
        P6LsNoteQ residualBefore, ResidualNormFree
      End If
      IncrementLogLineSearchAlpha alpha
      P3ApplyLineSearch = True
      Exit Function
    End If
    P3RestoreCommittedMaterialState False
    alpha = 0.5 * alpha
    P3RequestTangentRebuild "LINESEARCH_CUT"
    P3LineSearchCuts = P3LineSearchCuts + 1
NextLineSearchAlpha:
  Next tryCount
  If bestAlpha > 0# And bestRes < residualBefore Then
    For i = 0 To lastDof
      If NodeCond(i) <> 0 Then
        TDisp(i) = P3LineSearchSavedT(i) + Disp(i)
      Else
        TDisp(i) = P3LineSearchSavedT(i) + bestAlpha * Disp(i)
      End If
      UDisp(i) = TDisp(i)
    Next i
    If Not P3EvaluateTrialState(incrementBase, internalForce) Then
      mLineSearchMaterialRejects = mLineSearchMaterialRejects + 1
      If P3MaterialFailureIsFatal() Then
        mLineSearchFailure = "LINESEARCH_MATERIAL_FATAL"
        For i = 0 To lastDof
          TDisp(i) = P3LineSearchSavedT(i)
          UDisp(i) = P3LineSearchSavedT(i)
        Next i
        P3RestoreCommittedMaterialState False
        Exit Function
      End If
      P3RestoreCommittedMaterialState False
      P3ClearTransientFailure
      mLineSearchFailure = "LINESEARCH_BEST_STATE_REJECT"
      GoTo LineSearchReject
    End If
    P3UpdateResidualMetrics targetForce, internalForce
    If ResidualNormFree < residualBefore Then
      trialCorr = 0#
      P3ApplyCorrectionRatioFromDir bestAlpha, P3LineSearchSavedT, trialCorr
      correctionRatio = trialCorr
      P3AcceptDampedLineSearch bestAlpha, residualBefore
      P3LineSearchCuts = P3LineSearchCuts + 1
      IncrementLogLineSearchAlpha bestAlpha
      P3ApplyLineSearch = True
      Exit Function
    End If
  End If
LineSearchReject:
  If Len(mLineSearchFailure) = 0 Then
    If bestAlpha <= 0# Then mLineSearchFailure = "LINESEARCH_NO_VALID_STATE" Else mLineSearchFailure = "LINESEARCH_NO_REDUCTION"
  End If
  For i = 0 To lastDof
    TDisp(i) = P3LineSearchSavedT(i)
    UDisp(i) = P3LineSearchSavedT(i)
  Next i
  P3RestoreCommittedMaterialState False
  P3ClearTransientFailure
  ' TDisp is the last valid Newton iterate, not the committed increment origin.
  ' Recreate its stress, tangent, internal force and active plastic set together.
  ' Otherwise a rejected alpha leaves committed (often zero) plastic points in
  ' the SRM failure classifier and a stale candidate force in residual metrics.
  If Not P3EvaluateTrialState(incrementBase, internalForce) Then
    mLineSearchFailure = "LINESEARCH_RESTORE_STATE_FAILURE"
    P3LineSearchRetryCorrection = False
    Exit Function
  End If
  P3UpdateResidualMetrics targetForce, internalForce
  P3RequestTangentRebuild "LINESEARCH_RETRY"
  P3LineSearchRetryCorrection = True
  P3LineSearchCuts = P3LineSearchCuts + 1
End Function

Private Sub P3ApplyCorrectionRatioFromDir(ByVal alpha As Double, ByRef savedT() As Double, ByRef correctionRatio As Double)
  Dim i As Long, correctionNorm As Double, totalNorm As Double
  correctionNorm = 0#: totalNorm = 0#
  For i = 0 To lastDof
    If NodeCond(i) = 0 Then
      If Abs(alpha * Disp(i)) > correctionNorm Then correctionNorm = Abs(alpha * Disp(i))
      If Abs(TDisp(i)) > totalNorm Then totalNorm = Abs(TDisp(i))
    End If
  Next i
  If totalNorm < P3DispRef Then
    If P3DispRef < 0.000000000001 Then
      correctionRatio = correctionNorm
    Else
      correctionRatio = correctionNorm / P3DispRef
    End If
  Else
    correctionRatio = correctionNorm / totalNorm
  End If
End Sub

Private Function P3BaseGlobalIterationLimit() As Long
  P3BaseGlobalIterationLimit = P3_MAX_GLOBAL_ITERATIONS
  If P3FlowPolicyIsInconsistent() Then
    P3BaseGlobalIterationLimit = P3_INCO_MAX_GLOBAL_ITERATIONS
    If P3IncoElasticCorrection Then P3BaseGlobalIterationLimit = P3_INCO_ELASTIC_MAX_ITERATIONS
  End If
End Function

Private Function P3GlobalIterationLimit(ByVal iteration As Long) As Long
  P3GlobalIterationLimit = NewtonProgressLimit(P3BaseGlobalIterationLimit(), iteration)
End Function

Private Function P3ConfiguredInitialStep(ByVal legacyStep As Double) As Double
  Dim count As Double
  count = P6ReadSetting("STATIC_INITIAL_STEPS", 0#)
  If Not P2IsFinite(count) Or count < 0# Or count > 100000# Then
    Err.Raise vbObjectError + 3271, "P3ConfiguredInitialStep", "STATIC_INITIAL_STEPS must be 0 or an integer from 1 to 100000."
  End If
  If count <> Fix(count) Then Err.Raise vbObjectError + 3271, "P3ConfiguredInitialStep", "STATIC_INITIAL_STEPS must be an integer."
  P3ConfiguredInitialStep = legacyStep
  If count > 0# Then P3ConfiguredInitialStep = 1# / count
End Function

Private Function P3ConfiguredMaximumStep() As Double
  Dim raw As String, maximum As Double
  On Error GoTo InvalidSetting
  raw = P6ReadTextSetting("STATIC_MAX_STEP", CStr(P3_MAX_STEP_SIZE))
  If Not IsNumeric(raw) Then GoTo InvalidSetting
  maximum = CDbl(raw)
  If Not P2IsFinite(maximum) Or maximum < P3_MIN_STEP_FACTOR Or maximum > 1# Then GoTo InvalidSetting
  P3ConfiguredMaximumStep = maximum
  Exit Function
InvalidSetting:
  If Err.Number <> 0 And Err.Number <> 6 And Err.Number <> 13 Then Err.Raise Err.Number, Err.Source, Err.Description
  Err.Clear
  Err.Raise vbObjectError + 3272, "P3ConfiguredMaximumStep", "STATIC_MAX_STEP must be between 0.000001 and 1."
End Function

Private Sub P3AcceptedNewtonStep(ByRef stepSize As Double, ByVal iterations As Long, ByVal recoveryRatio As Double, ByRef action As String)
  If iterations <= 2 Then
    stepSize = stepSize * 1.5: action = "GROW_1_5"
  ElseIf iterations <= 5 Then
    action = "KEEP"
    If recoveryRatio > 1# Then
      stepSize = stepSize * recoveryRatio: action = "RECOVER_1_1"
    End If
  ElseIf P6ReadSetting("STATIC_KEEP_ACCEPTED_STEP", 0#) = 1# Then
    ' Only converged normal-Newton increments reach this helper.
    ' Failed attempts retain their independent rollback/cutback policy.
    action = "KEEP_CONVERGED"
  ElseIf iterations <= 8 Then
    stepSize = stepSize * 0.7: action = "SHRINK_0_7"
  Else
    stepSize = stepSize * 0.5: action = "SHRINK_0_5"
  End If
End Sub

' BEGIN_P7_PROBE
' A proven first accepted step from a preceding Fs may seed the first half
' step. Only allow one halving, and keep the original final depth.
Private Function P7SeedDepth(ByVal h As Double, ByVal priorAccepted As Double) As Long
  If Not P2IsFinite(priorAccepted) Or priorAccepted <= 0# Then Exit Function
  If priorAccepted > 0.5 * h Or priorAccepted < P3_MIN_STEP_FACTOR Then Exit Function
  P7SeedDepth = 1
End Function

' Return the total number of halvings from the second failed step.
' A predicted residual only chooses a target. It never accepts or rejects Fs.
Private Function P7ProbeDepth(ByVal firstBest As Double, ByVal firstEnd As Double, _
                              ByVal best As Double, ByVal last As Double, ByVal h As Double) As Long
  Dim depth As Long, projected As Double
  P7ProbeDepth = 1
  If Not P2IsFinite(firstBest) Or Not P2IsFinite(firstEnd) Then Exit Function
  If Not P2IsFinite(best) Or Not P2IsFinite(last) Then Exit Function
  If firstBest <= 0# Or firstEnd <= 0# Or best <= 4# * P3_ENGINEERING_RESIDUAL Then Exit Function
  If last < 2# * best Or firstEnd < 2# * firstBest Then Exit Function
  ' Require the minima AND endpoints to scale with the halved load (within 5%).
  If Abs(best - firstBest * 0.5) > firstBest * 0.025 Then Exit Function
  If Abs(last - firstEnd * 0.5) > firstEnd * 0.025 Then Exit Function
  projected = best
  Do While depth < P3_MAX_STEP_RETRIES - 1 And projected > P3_ENGINEERING_RESIDUAL
    If h * 0.5 < P3_MIN_STEP_FACTOR Then Exit Do
    h = h * 0.5
    projected = projected * 0.5
    depth = depth + 1
  Loop
  If depth > 1 Then P7ProbeDepth = depth
End Function
Private Function P7Median5(ByRef history() As Double, ByVal startAt As Long) As Double
  Dim v(0 To 4) As Double, i As Long, j As Long, temp As Double
  For i = 0 To 4
    v(i) = history(startAt + i)
    For j = i To 1 Step -1
      If v(j - 1) <= v(j) Then Exit For
      temp = v(j): v(j) = v(j - 1): v(j - 1) = temp
    Next j
  Next i
  P7Median5 = v(2)
End Function

' A missing/invalid history must never authorize a shortcut.
Private Function P7MedianRatio(ByRef history() As Double, ByVal n As Long) As Double
  Dim i As Long, refMedian As Double, recentMedian As Double
  If n < 19 Then Exit Function
  For i = 1 To 19
    If Not P2IsFinite(history(i)) Or history(i) <= 0# Then Exit Function
  Next i
  refMedian = P7Median5(history, 6)
  recentMedian = P7Median5(history, 15)
  If refMedian < 1# Then
    If recentMedian > refMedian * 1E+300 Then Exit Function
  End If
  P7MedianRatio = recentMedian / refMedian
End Function

' A shortened retry can only schedule a smaller load, never decide the Fs result.
Private Function P7EarlyDepth(ByVal iter As Long, ByVal matches As Long, ByVal lastBest As Long, _
    ByVal firstBest As Double, ByVal firstEnd As Double, ByVal best As Double, _
    ByVal residual As Double, ByVal previous As Double, ByVal h As Double, ByVal medianRatio As Double) As Long
  If Not P2IsFinite(medianRatio) Or medianRatio < 1# Then Exit Function
  If iter < 20 Or iter >= P3_MAX_GLOBAL_ITERATIONS - 5 Then Exit Function
  If matches < 12 Or iter - lastBest < 6 Or residual < previous Then Exit Function
  If best <= 4# * P3_ENGINEERING_RESIDUAL Or residual < 2# * best Then Exit Function
  If best < firstBest * 0.475 Then Exit Function
  P7EarlyDepth = P7ProbeDepth(firstBest, firstEnd, firstBest * 0.5, firstEnd * 0.5, h)
End Function
' END_P7_PROBE

' BEGIN_P7_PROGRESS_FUNCTIONS
Private Sub P7ProgressReset(ByVal mode As String, ByVal totalNewton As Long)
  Dim blank As P7ProgressState
  mP7Progress = blank
  mode = UCase$(Trim$(mode))
  If mode <> "OBSERVE" And mode <> "STOP" Then Exit Sub
  If totalNewton < 0 Then Exit Sub
  mP7Progress.mode = mode
  mP7Progress.previousNewton = totalNewton
End Sub

Private Function P7ProgressMedianTail() As Double
  Dim i As Long, j As Long, x As Double, a(1 To 4) As Double
  For i = 1 To 4
    x = mP7Progress.h(4 + i)
    j = i
    Do While j > 1
      If a(j - 1) <= x Then Exit Do
      a(j) = a(j - 1)
      j = j - 1
    Loop
    a(j) = x
  Next i
  P7ProgressMedianTail = 0.5 * (a(2) + a(3))
End Function

' Only committed steps advance the window. Counter differences include every
' rejected attempt and same-target retry since the preceding accepted load.
Private Function P7ProgressAccept(ByVal lambdaNow As Double, ByVal totalNewton As Long, ByVal relRes As Double) As Boolean
  Dim j As Long, i As Long, nearCount As Long, work As Long
  Dim gain As Double, velocity As Double, widthRatio As Double
  Dim recovered As Boolean, hit As Boolean, decision As String, velocityText As String
  With mP7Progress
    If Len(.mode) = 0 Then Exit Function
    If Not P2IsFinite(lambdaNow) Or Not P2IsFinite(relRes) Then GoTo InvalidSample
    If lambdaNow <= .previousLambda Or lambdaNow > 1# + 0.000000000001 Or relRes < 0# Then GoTo InvalidSample
    If totalNewton < .previousNewton Then GoTo InvalidSample
    If lambdaNow >= 0.99 Then
      .mode = vbNullString
      Exit Function
    End If
    .accepted = .accepted + 1
    If .accepted = 1 Then
      If lambdaNow < 1E-250 Then GoTo InvalidSample
      .firstStep = lambdaNow
      .previousLambda = lambdaNow
      .previousNewton = totalNewton
      Exit Function
    End If
    j = 1 + ((.accepted - 2) Mod 8)
    .h(j) = lambdaNow - .previousLambda
    .residual(j) = relRes
    .windowNewton = .windowNewton + (totalNewton - .previousNewton)
    .previousLambda = lambdaNow
    .previousNewton = totalNewton
    If j < 8 Then Exit Function

    For i = 1 To 8
      gain = gain + .h(i)
      If .residual(i) >= 0.25 * P3_ENGINEERING_RESIDUAL Then nearCount = nearCount + 1
    Next i
    velocityText = "NA"
    If .windowNewton > 0 Then
      velocity = gain / .windowNewton
      velocityText = CStr(velocity)
    End If
    widthRatio = P7ProgressMedianTail() / .firstStep
    recovered = (.h(7) >= .firstStep / 4# And .h(8) >= .firstStep / 4#) Or _
        (.residual(7) <= 0.1 * P3_ENGINEERING_RESIDUAL And .residual(8) <= 0.1 * P3_ENGINEERING_RESIDUAL)
    hit = gain <= 0.001 And .windowNewton > 0 And velocity <= 0.00001 And _
        widthRatio <= 0.125 And nearCount >= 6 And Not recovered
    If hit Then
      .streak = .streak + 1
      .costs(1) = .costs(2): .costs(2) = .costs(3): .costs(3) = .windowNewton
      work = .costs(1) + .costs(2) + .costs(3)
      If .streak >= 3 And work >= 100 Then
        If .reported Then
          decision = "PERSIST"
        Else
          .reported = True
          If lambdaNow <= 0.01 Then
            decision = "WOULD_STOP"
            P7ProgressAccept = (.mode = "STOP")
          Else
            decision = "SIGNAL_ONLY"
          End If
        End If
      ElseIf .streak = 1 Then
        decision = "WATCH"
      Else
        decision = "CONFIRM"
      End If
    Else
      .streak = 0
      .costs(1) = 0: .costs(2) = 0: .costs(3) = 0
      decision = "CLEAR"
    End If
    P6SolverEvent "P7_PROGRESS_WINDOW", "event=" & decision & ";mode=" & .mode & ";version=1;first=" & CStr(.accepted - 7) & _
        ";last=" & CStr(.accepted) & ";lambda=" & CStr(lambdaNow) & ";h1=" & CStr(.firstStep) & _
        ";gain=" & CStr(gain) & ";newton=" & CStr(.windowNewton) & ";per_newton=" & velocityText & _
        ";step_ratio=" & CStr(widthRatio) & ";near=" & CStr(nearCount) & ";recover=" & CStr(recovered) & _
        ";streak=" & CStr(.streak) & ";recent_newton=" & CStr(work)
    .windowNewton = 0
  End With
  Exit Function
InvalidSample:
  P6SolverEvent "P7_PROGRESS_WINDOW", "event=INVALID;mode=" & mP7Progress.mode & ";version=1"
  P7ProgressReset "OFF", 0
End Function
' END_P7_PROGRESS_FUNCTIONS

Private Sub P7StopAfterCommit(ByVal lambdaNow As Double, ByVal correctionRatio As Double)
  Dim i As Long
  StepRecoveryTerminateWindow
  P3ResetFailureDiagnostics
  P3FailureKind = "ACCEPTED_PROGRESS_STALL"
  P3FailureLambda = lambdaNow: P3FailureResidual = RelativeResidualFree
  P3FailureCorrection = correctionRatio: P3FailureLinearResidual = P6IterativeLastResidual
  P3FailurePlasticPoints = P3ActivePlasticPointCount
  For i = 0 To lastDof
    If Abs(TDisp(i)) > P3FailureMaxDisp Then P3FailureMaxDisp = Abs(TDisp(i))
  Next i
  P3SrmTrialFailNote = "荷重進捗停滞により打ち切り。最終受理荷重 " & Format$(lambdaNow * 100#, "0.000000") & "%。全荷重での収束は未判定。"
  SetAnalysisFailure RESULT_NONCONVERGED, P3SrmTrialFailNote, vbObjectError + 3288, -1, -1, CurrentIncrement, CurrentIteration
  P6SolverEvent "P7_PROGRESS_STOP", "cause=" & P3FailureKind & ";lambda=" & CStr(lambdaNow) & ";boundary=UNDETERMINED"
End Sub

' BEGIN_P8_STEPS
' Return an absolute depth on the ordinary halving ladder. A shallow hint
' has little benefit and is a poor predictor near a change in material regime.
Private Function P8SeedDepth(ByVal h As Double, ByVal prior As Double, ByVal priorFs As Double, ByVal fs As Double) As Long
  Dim depth As Long
  If Not P2IsFinite(prior) Or Not P2IsFinite(h) Then Exit Function
  If Not P2IsFinite(priorFs) Or Not P2IsFinite(fs) Then Exit Function
  If priorFs <= 0# Or fs <= priorFs Or prior < P3_MIN_STEP_FACTOR Or h <= 0# Then Exit Function
  For depth = 1 To P3_MAX_STEP_RETRIES
    h = h * 0.5
    If h < P3_MIN_STEP_FACTOR Then Exit Function
    If h = prior And depth >= 2 Then P8SeedDepth = depth: Exit Function
  Next depth
End Function

' Two complete, iteration-limited histories must exhibit load scaling.
' Project the terminal residual to choose a trial, never to classify a trial.
' If even the last permitted step is not promising, retain all normal attempts.
Private Function P8PredictDepth(ByVal firstBest As Double, ByVal firstEnd As Double, _
    ByVal best As Double, ByVal last As Double, ByVal matched As Long, ByVal h As Double) As Long
  Dim depth As Long
  If matched < 12 Or Not P2IsFinite(h) Or h <= 0# Then Exit Function
  If Not P2IsFinite(firstBest) Or Not P2IsFinite(firstEnd) Then Exit Function
  If Not P2IsFinite(best) Or Not P2IsFinite(last) Then Exit Function
  If best <= P3_ENGINEERING_RESIDUAL Or firstBest <= 0# Or last < best Or firstEnd < firstBest Then Exit Function
  If Abs(best - firstBest * 0.5) > firstBest * 0.025 Then Exit Function
  If Abs(last - firstEnd * 0.5) > firstEnd * 0.025 Then Exit Function
  For depth = 2 To P3_MAX_STEP_RETRIES
    h = h * 0.5
    If h < P3_MIN_STEP_FACTOR Then Exit Function
    last = last * 0.5
    If last <= P3_ENGINEERING_RESIDUAL Then
      If depth > 2 Then P8PredictDepth = depth
      Exit Function
    End If
  Next depth
End Function
' END_P8_STEPS

Private Function P3RunLoadStages() As Boolean
  Dim progressStage As Boolean, predictStage As Boolean, p8Stage As Boolean
  Dim suggested As Long, resumeDepth As Long, missedDepth As Long
  Dim probeStage As Boolean, probeDepth As Long, earlyDepth As Long
  Dim samples(0 To P3_MAX_GLOBAL_ITERATIONS) As Double, matched As Long
  Dim bestIter As Long, prevSample As Double, prefixOk As Boolean
  Dim medianRatio As Double, medianLogged As Boolean
  Dim seedDepth As Long
  Dim firstBest As Double, firstEnd As Double, attemptBest As Double
  Dim targetForce() As Double, incrementBase() As Double, internalForce() As Double
  Dim i As Long, stageId As Long, stageSteps As Long, localIteration As Long
  Dim stageFactor As Double, targetFactor As Double, stepSize As Double, baseStepSize As Double, correctionRatio As Double
  Dim selfWeightFactor As Double, appliedFactor As Double, prescribedFactor As Double
  Dim retryCount As Long, failedError As Long, failedElement As Long, failedGauss As Long
  Dim failedIncrement As Long, failedIteration As Long, failedStatus As String, failedMessage As String
  Dim hasSelfWeight As Boolean, hasAppliedLoad As Boolean, hasPrescribedDisp As Boolean
  Dim selfWeightSquare As Double, appliedSquare As Double, previousDisplacementForceSquare As Double
  Dim lockedForceSquare As Double, maximumStep As Double
  Dim converged As Boolean, boundaryOk As Boolean
  Dim wantGravity As Boolean, wantApply As Boolean
  Dim lineSearchRebuildUsed As Boolean
  Dim gravityRan As Boolean, applyRan As Boolean
  Dim duMax As Double
  Dim predictorUsed As Boolean, accelerationRetried As Boolean, correctionBuilt As Boolean
  Dim predictorFailureMemo As String
  Dim logStepAction As String, recoveryRatio As Double, boundedNextStep As Double
  Dim stagnationCount As Long, elasticRetried As Boolean, newtonRetried As Boolean, elasticPreference As Boolean
  Dim elWinRes As Double, elWinIter As Long, elRate As Double, elNeed As Double
  P3IncoElasticCorrection = False
  P3ApplyNewtonPolicy P3RunLogKind
  maximumStep = P3ConfiguredMaximumStep()
  GWBeginLoad
  If P3SrmEnabled Then P6SolverEvent "SRM_MATERIAL_FORCE", "hourglass_force=False;newton_hourglass_tangent=False;elastic_hourglass_tangent=iteration_regularization"
  P3ResetFailureDiagnostics
  P3EvalSkipCount = 0
  P3TangentDirtyRebuildCount = 0
  P3ElasticFastCount = 0
  P3TrialStateValid = False
  If Not P3SrmTrialRunning Then P3LastSuccessStepSize = 0#
  ReDim targetForce(lastDof)
  ReDim incrementBase(lastDof)
  ReDim internalForce(lastDof)
  selfWeightSquare = 0#: appliedSquare = 0#
  For i = 0 To lastDof
    selfWeightSquare = selfWeightSquare + P3SelfWeightForce(i) * P3SelfWeightForce(i)
    appliedSquare = appliedSquare + P3AppliedForce(i) * P3AppliedForce(i)
  Next i
  hasSelfWeight = (selfWeightSquare > 1E-30)
  hasAppliedLoad = (appliedSquare > 1E-30)
  hasPrescribedDisp = P3HasNonzeroPrescribedDisp()
  P3ForceRef = Sqr(selfWeightSquare) + Sqr(appliedSquare)
  If GWActive And P3ForceRef <= 0.000000000001 Then P3ForceRef = GWCharacteristicForce()
  If P3ForceRef <= 0.000000000001 Then
    ' During force unloading, zero target load is not the characteristic scale.
    ' Retain the last committed external load; do not demand roundoff / 1E-12.
    For i = 0 To lastDof
      lockedForceSquare = lockedForceSquare + (P3LockedSelfWeight(i) + P3LockedApplied(i)) ^ 2
    Next i
    If lockedForceSquare > 0# Then P3ForceRef = Sqr(lockedForceSquare)
  End If
  If P3ForceRef <= 0.000000000001 And P3CommittedBoundaryReady Then
    ' Retain the committed displacement-load reaction scale during unloading.
    ' A kinematic reset has zero committed displacement and must not reuse it.
    For i = 0 To lastDof
      If P3CommittedNodeCond(i) <> 0 And Abs(P3CommittedBoundaryDisp(i)) > 1E-30 And Abs(P3CommittedDisp(i)) > 1E-30 Then
        previousDisplacementForceSquare = previousDisplacementForceSquare + P3FinalInternalForce(i) * P3FinalInternalForce(i)
      End If
    Next i
    If previousDisplacementForceSquare > 0# Then P3ForceRef = Sqr(previousDisplacementForceSquare)
  End If
  If P3ForceRef < 0.000000000001 Then P3ForceRef = 0.000000000001
  P3DispRef = P5ModelScale * 0.000001
  If P3DispRef < 0.000000000001 Then P3DispRef = 0.000000000001
  P3PrevResidualNorm = 0#
  P3RequestTangentRebuild "STAGE_START"
  P3TangentStaleIters = 0
  P3ModifiedNewtonSkips = 0
  P3LineSearchCuts = 0
  P3JointAssembleCount = 0
  wantGravity = P3PlanWantsKind("GRAVITY")
  If GWNeedsRamp() Then wantGravity = True
  wantApply = P3PlanWantsKind("APPLY")
  gravityRan = False
  applyRan = False
  P3RunLoadStages = False
  For stageId = 1 To 2
    P3IncoElasticCorrection = False
    elasticPreference = False
    If stageId = 1 Then
      If Not wantGravity Then GoTo P3NextStage
      If Not hasSelfWeight And Not P3VectorHasChange(P3LockedSelfWeight, P3SelfWeightForce) And Not GWNeedsRamp() Then GoTo P3NextStage
      stepSize = P3_GRAVITY_STEP_SIZE
    Else
      If Not wantApply Then GoTo P3NextStage
      If Not hasAppliedLoad And Not hasPrescribedDisp And Not P3VectorHasChange(P3LockedApplied, P3AppliedForce) And Not P3PrescribedBoundaryChanged() Then GoTo P3NextStage
      stepSize = P3_APPLY_STEP_SIZE
      If P3SrmTrialRunning And P3LastSuccessStepSize >= P3_APPLY_STEP_SIZE Then
        stepSize = P3LastSuccessStepSize
      End If
    End If
    stepSize = P3ConfiguredInitialStep(stepSize)
    elasticPreference = P6PreferElasticStart()
    If elasticPreference Then P6SolverEvent "ELASTIC_CORRECTION_START", "reason=LARGE_GMRES;dof=" & CStr(nDof) & ";force_law=NONASSOCIATED_UNCHANGED"
    If stepSize > maximumStep Then stepSize = maximumStep
    If stepSize < P3_MIN_STEP_FACTOR Then stepSize = P3_MIN_STEP_FACTOR
    AccelResetStage
    P3AccelResetAA
    If AccelV1 Or AccelV2a Or AccelV2b Or AccelV4 Or AccelV5 Then P3RequestTangentRebuild "STAGE_START"
    P3CaptureStageStartDisp
    stageFactor = 0#
    probeStage = mP7ProbeEnabled And Not mP7ProbeUsed And P3SrmTrialRunning And stageId = 1 And Not hasPrescribedDisp
    ' Capture eligibility before the first accepted increment disarms probeStage.
    progressStage = False
    If probeStage Or (mP7SearchActive And P3SrmTrialRunning And stageId = 1 And Not hasPrescribedDisp) Then
      If mP7SearchActive Then
        P7ProgressReset mP7SearchMode, P6PerfNewtonCount
      Else
        P7ProgressReset P6ReadTextSetting("SRM_PROGRESS_MODE", "OFF"), P6PerfNewtonCount
      End If
      progressStage = Len(mP7Progress.mode) > 0
      If progressStage Then P6SolverEvent "P7_PROGRESS_ACTIVE", "mode=" & mP7Progress.mode & ";version=1;fs=" & CStr(P3CurrentStrengthFactor)
    End If
    seedDepth = 0
    If probeStage Then
      seedDepth = P7SeedDepth(stepSize, P6ReadSetting("SRM_PREV_ACCEPTED_STEP", 0#))
      If seedDepth = 1 Then
        stepSize = stepSize * 0.5
        mP7ProbeUsed = True
        P6SolverEvent "P7_INITIAL_STEP", "step=" & CStr(stepSize)
      End If
    End If
    baseStepSize = stepSize
    StepRecoveryResetStage baseStepSize
    retryCount = 0
    p8Stage = mP7SearchActive And progressStage And Not mP8Verify
    predictStage = p8Stage And mP8Predict
    resumeDepth = -1: missedDepth = -1
    If p8Stage And mP8Inherit And mP8PassFs = P3SrmLower Then
      suggested = P8SeedDepth(stepSize, mP8PassStep, mP8PassFs, P3CurrentStrengthFactor)
      If suggested > 0 Then
        resumeDepth = 0: retryCount = suggested: predictStage = False
        stepSize = baseStepSize / (2# ^ suggested)
        P3RestoreCommittedMaterialState
        StepRecoveryCutback stepSize
        P6SolverEvent "P8_INHERIT", "from_fs=" & CStr(mP8PassFs) & ";depth=" & CStr(suggested) & ";step=" & CStr(stepSize)
      End If
    End If
    firstBest = 0#: firstEnd = 0#
    If probeStage Then P6SolverEvent "P7_ACTIVE", "policy=PROBE;early=ON;factor=EXACT;median=15-19/6-10;fs=" & CStr(P3CurrentStrengthFactor)
    Do While stageFactor < 1# - 0.000000000001
      targetFactor = stageFactor + stepSize
      If targetFactor > 1# Then targetFactor = 1#
      P6PhysLambda = targetFactor
      P6PhysStep = stepSize
      prescribedFactor = P3PrescribedFactor(stageId, targetFactor)
      ' Carry a successful elastic correction within this load stage. A failed
      ' carried attempt gets one clean Newton retry, not an endless mode cycle.
      P3IncoElasticCorrection = elasticPreference
      elasticRetried = P3IncoElasticCorrection
      newtonRetried = Not P3IncoElasticCorrection
      accelerationRetried = P3IncoElasticCorrection
      AccelBaselineRetry = P3IncoElasticCorrection
      If P3IncoElasticCorrection Then P6SolverEvent "ELASTIC_CORRECTION_CARRY", "lambda_start=" & Format$(stageFactor, "0.000000000000") & ";lambda_target=" & Format$(targetFactor, "0.000000000000")
      AdaptiveBeginIncrement stageFactor, targetFactor
P3RetrySameIncrement:
      attemptBest = 1E+100
      mP7Collect = probeStage: mP7HistoryCount = 0
      medianRatio = 0#: medianLogged = False: probeDepth = 1
      earlyDepth = 0: matched = 0: bestIter = 0: prevSample = 0#: prefixOk = True
      If mP7ProbeEnabled Or mP7SearchActive Then P7CacheAttempt (stageId = 1 And stageFactor = 0# And Not hasPrescribedDisp)
      StepRecoveryBeginAttempt
      IncrementLogBegin P3SuccessfulIncrementCount + 1, stageFactor, targetFactor, stepSize, retryCount, AccelBaselineRetry
      P3AccelResetAA
      AccelFirstReusePending = False
      If accelerationRetried Then P3TrialStateValid = False
      P3CopyCommittedDispToTrial
      For i = 0 To lastDof
        incrementBase(i) = P3CommittedDisp(i)
      Next i
      predictorFailureMemo = P3SrmTrialFailNote
      P3ApplyIncrementPredictor targetFactor - stageFactor, prescribedFactor, predictorUsed
      ' Compare contact Newton/line-search residuals on the SAME Dirichlet boundary.
      ' The optional predictor is disabled for JOINT; without lifting, the old
      ' equilibrium residual is compared with a different prescribed displacement.
      If P3HasJointElements Then
        For i = 0 To lastDof
          If NodeCond(i) <> 0 Then
            TDisp(i) = P3TargetBoundaryDisp(i, prescribedFactor)
            UDisp(i) = TDisp(i)
          End If
        Next i
        P3TrialStateValid = False
      End If
      IncrementLogPredictorUsed predictorUsed
      If P6MixedUP Then P6UpdateContinuityG
      If stageId = 1 Then
        selfWeightFactor = targetFactor
        appliedFactor = 0#
      Else
        selfWeightFactor = 0#
        appliedFactor = targetFactor
      End If
      If stageId = 1 Then GWTrialFactor targetFactor
      P3BuildTargetForce selfWeightFactor, appliedFactor, targetForce
      P3ClearTransientFailure
      mAccelAttemptFailure = "": mLineSearchFailure = "": mLineSearchTries = 0: mLineSearchMaterialRejects = 0: mLineSearchBestQ = -1#
      localIteration = 0: correctionRatio = 0#: converged = False: stagnationCount = 0
      NewtonProgressReset P3BaseGlobalIterationLimit()
      elWinRes = 0#: elWinIter = 0
      P6LsWatch = False
      P3PrevResidualNorm = 0#
      P3TangentStaleIters = 0
      lineSearchRebuildUsed = False
      Do
        AccelBeginIteration
        CurrentIncrement = P3SuccessfulIncrementCount + 1
        CurrentIteration = localIteration
        If P3TrialStateValid Then
          P3EvalSkipCount = P3EvalSkipCount + 1
        Else
          If Not P3EvaluateTrialState(incrementBase, internalForce) Then
            mAccelAttemptFailure = "TRIAL_STATE_FAILURE"
            Exit Do
          End If
        End If
        P3UpdateResidualMetrics targetForce, internalForce
        NewtonProgressRecord localIteration, RelativeResidualFree
        If probeStage Or predictStage Then
          If Not P2IsFinite(RelativeResidualFree) Then probeStage = False: predictStage = False
          If RelativeResidualFree < attemptBest Then
            attemptBest = RelativeResidualFree: bestIter = localIteration
          End If
          If localIteration <= P3_MAX_GLOBAL_ITERATIONS Then
            If retryCount = 0 Then
              samples(localIteration) = RelativeResidualFree
            ElseIf retryCount = 1 Then
              If samples(localIteration) <= 0# Or Abs(RelativeResidualFree - 0.5 * samples(localIteration)) > 0.025 * samples(localIteration) Then prefixOk = False
              If prefixOk Then matched = matched + 1
            End If
          End If
        End If
        P3UpdateBoundaryDispError prescribedFactor
        boundaryOk = P3BoundaryDispSatisfied()
        If RelativeResidualFree <= P3_ENGINEERING_RESIDUAL And boundaryOk Then
          If localIteration = 0 Then
            If Not hasPrescribedDisp Or P3MaxBoundaryDispError <= 0.000000000001 Then
              converged = True
              If P3TangentAge = 1 Then P6Age1Success = P6Age1Success + 1
              Exit Do
            End If
          ElseIf correctionRatio <= P3_ENGINEERING_CORRECTION Or RelativeResidualFree <= P3_RESIDUAL_TOLERANCE Then
            converged = True
            If P3TangentAge = 1 Then P6Age1Success = P6Age1Success + 1
            Exit Do
          End If
        End If
        If probeStage And Not medianLogged And mP7HistoryCount = 19 Then
          medianRatio = P7MedianRatio(mP7History, mP7HistoryCount)
          medianLogged = True
          P6SolverEvent "P7_MEDIAN", "iteration=" & CStr(localIteration) & ";retry=" & CStr(retryCount) & _
              ";D=" & CStr(medianRatio) & ";prefix=" & CStr(Abs(CLng(prefixOk))) & ";matched=" & CStr(matched)
        End If
        If probeStage And retryCount = 1 And prefixOk And Not predictorUsed And Not accelerationRetried Then
          If boundaryOk And Not P3UserCancel And Not P3SearchFatal And Not NewtonProgressReduction(RelativeResidualFree, prevSample) Then
            earlyDepth = P7EarlyDepth(localIteration, matched, bestIter, firstBest, firstEnd, attemptBest, RelativeResidualFree, prevSample, stepSize, medianRatio)
            If earlyDepth > 1 Then
              mAccelAttemptFailure = "P7_EARLY_CUTBACK"
              P6SolverEvent "P7_EARLY_CUTBACK", "iteration=" & CStr(localIteration) & ";matched=" & CStr(matched) & ";best=" & CStr(attemptBest) & _
                  ";D=" & CStr(medianRatio) & ";since_best=" & CStr(localIteration - bestIter) & ";rebound=" & CStr(RelativeResidualFree / attemptBest)
              SetAnalysisFailure RESULT_NONCONVERGED, "P7 provisional cutback", vbObjectError + 3202, -1, -1, CurrentIncrement, CurrentIteration
              Exit Do
            End If
          End If
          prevSample = RelativeResidualFree
        End If
        If localIteration >= P3GlobalIterationLimit(localIteration) Then
          mAccelAttemptFailure = "GLOBAL_ITERATION_LIMIT"
          SetAnalysisFailure RESULT_NONCONVERGED, "P3全体反復が上限回数に達しました。Ver=" & FEM_BUILD_STAMP & " 相対残差=" & Format$(RelativeResidualFree, "0.000E+00") & " 補正比=" & Format$(correctionRatio, "0.000E+00") & " 拘束変位誤差=" & Format$(P3MaxBoundaryDispError, "0.000E+00") & "。状態は前増分へ戻します。", vbObjectError + 3207, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
          Exit Do
        End If
        For i = 0 To lastDof
          Disp(i) = 0#
          If NodeCond(i) <> 0 Then Disp(i) = P3TargetBoundaryDisp(i, prescribedFactor) - TDisp(i)
          force(i) = targetForce(i) - internalForce(i)
        Next i
        correctionBuilt = False
        If P3ShouldRebuildTangent(localIteration, ResidualNormFree) Then
          correctionBuilt = True
          P6NoteAgeOutcome True
          P6PhysOnRebuild
          If Not P3RebuildTangentFromSpmat() Then
            mAccelAttemptFailure = "TANGENT_BUILD_FAILURE"
            Exit Do
          End If
        ElseIf P3JointContactChangedSinceFactor() Then
          P3TangentJustRebuilt = True
          P6InvalidateNumericTangent
          SetTotalMat
          P3JointAssembleCount = P3JointAssembleCount + 1
        Else
          P6NoteAgeOutcome False
          P3ModifiedNewtonSkips = P3ModifiedNewtonSkips + 1
          P6PerfModNewtonSkips = P6PerfModNewtonSkips + 1
        End If
        SetBoundaryCondition
        If Not BandSolver() Then
          If ResultStatus = RESULT_GLOBAL_SINGULAR And P3CanRegularizeCorrection() Then
            P3ClearTransientFailure
            If P3TrySymmetricCorrection(incrementBase, targetForce, internalForce, correctionRatio, localIteration) Then
              P3ClearTransientFailure
              If correctionRatio > P3MaxCorrection Then P3MaxCorrection = correctionRatio
              stagnationCount = 0: lineSearchRebuildUsed = False
              P3RequestTangentRebuild "SINGULAR_CORRECTION_RECOVERY"
              GoTo P3NextGlobalIteration
            End If
            If ResultStatus = RESULT_NOT_RUN Then SetAnalysisFailure RESULT_GLOBAL_SINGULAR, "接線の補正計算でも釣合い残差を減らせませんでした。", vbObjectError + 3305, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
          End If
          If P3FlowPolicyIsInconsistent() And Not P3IncoElasticCorrection And Not P3IsFatalFailure() Then
            ' Retry a failed Newton direction with the existing regularized
            ' residual minimization. Acceptance still requires actual force
            ' residual reduction under the unchanged constitutive law.
            P6SolverEvent "REGULARIZED_CORRECTION_REQUEST", "reason=LINEAR_SOLVER;linear_relres=" & Format$(P6IterativeLastResidual, "0.000E+00")
            P3ClearTransientFailure
            If P3TryResidualRecovery(incrementBase, targetForce, internalForce, correctionRatio, localIteration) Then
              P3ClearTransientFailure
              If correctionRatio > P3MaxCorrection Then P3MaxCorrection = correctionRatio
              stagnationCount = 0
              P3RequestTangentRebuild "RESIDUAL_RECOVERY"
              GoTo P3NextGlobalIteration
            End If
          End If
          mAccelAttemptFailure = "BAND_SOLVE_FAILURE"
          Exit Do
        End If
        P3NoteSolveAge
        P3GlobalIterationCount = P3GlobalIterationCount + 1
        P6PerfNewtonCount = P6PerfNewtonCount + 1
        localIteration = localIteration + 1
        P3PrevResidualNorm = ResidualNormFree
        If Not P3AccelApplyCorrection(incrementBase, targetForce, internalForce, correctionRatio, P3PrevResidualNorm, localIteration) Then
          If Len(mLineSearchFailure) > 0 Then mAccelAttemptFailure = mLineSearchFailure
          If Len(mAccelAttemptFailure) = 0 Then mAccelAttemptFailure = P3AccelFailureReason()
          StepRecoveryRejectedCorrection mAccelAttemptFailure
          IncrementLogNoteCorrectionFailure mAccelAttemptFailure
          AdaptiveV2aRejectedCorrection mAccelAttemptFailure
          If P3LineSearchRetryCorrection And Not lineSearchRebuildUsed Then
            lineSearchRebuildUsed = True
            P3RequestTangentRebuild "LINESEARCH_RETRY"
            If localIteration >= P3GlobalIterationLimit(localIteration) Then
              mAccelAttemptFailure = "GLOBAL_ITERATION_LIMIT_AFTER_LINESEARCH_RETRY"
              SetAnalysisFailure RESULT_NONCONVERGED, "P3全体反復が上限回数に達しました。Ver=" & FEM_BUILD_STAMP & " 相対残差=" & Format$(RelativeResidualFree, "0.000E+00") & " 補正比=" & Format$(correctionRatio, "0.000E+00") & " 拘束変位誤差=" & Format$(P3MaxBoundaryDispError, "0.000E+00") & "。状態は前増分へ戻します。", vbObjectError + 3207, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
              Exit Do
            End If
          Else
            Exit Do
          End If
        Else
          NewtonProgressRecord localIteration, RelativeResidualFree
          AccelNoteCorrection P3PrevResidualNorm, ResidualNormFree, correctionBuilt
          lineSearchRebuildUsed = False
          If correctionRatio > P3MaxCorrection Then P3MaxCorrection = correctionRatio
          If P3FlowPolicyIsInconsistent() And Not P3IncoElasticCorrection And RelativeResidualFree > P3_ENGINEERING_RESIDUAL Then
            If P3PrevResidualNorm > 0# And ResidualNormFree > 0.99 * P3PrevResidualNorm And correctionRatio < P3_ENGINEERING_CORRECTION And Not NewtonProgressReduction(ResidualNormFree, P3PrevResidualNorm) Then
              stagnationCount = stagnationCount + 1
            Else
              stagnationCount = 0
            End If
            If stagnationCount >= 4 Then
              P6SolverEvent "REGULARIZED_CORRECTION_REQUEST", "reason=GLOBAL_STAGNATION;relres=" & Format$(RelativeResidualFree, "0.000E+00")
              If P3TryResidualRecovery(incrementBase, targetForce, internalForce, correctionRatio, localIteration) Then
                P3ClearTransientFailure
                If correctionRatio > P3MaxCorrection Then P3MaxCorrection = correctionRatio
                stagnationCount = 0
                P3RequestTangentRebuild "RESIDUAL_RECOVERY"
                GoTo P3NextGlobalIteration
              End If
              If P3IsFatalFailure() Then Exit Do
              If localIteration >= P3GlobalIterationLimit(localIteration) Then
                ' Preserve the shared Newton/recovery budget failure instead
                ' of overwriting it with an early stagnation diagnosis.
                mAccelAttemptFailure = "GLOBAL_ITERATION_LIMIT"
                P3SetGlobalBudgetFailure
                Exit Do
              End If
              mAccelAttemptFailure = "GLOBAL_STAGNATION"
              SetAnalysisFailure RESULT_NONCONVERGED, "非関連流れの全体反復が停滞しました。残差が許容値に達していないため増分を縮小します。", vbObjectError + 3202, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
              Exit Do
            End If
          End If
          ' Elastic-correction contraction guard (INCONSISTENT only; DAVIS never enters).
          ' Near the limit load the elastic iteration contracts too slowly to reach the
          ' engineering residual within its budget; burning the full budget only delays
          ' the same cutback. Measure the geometric rate over 50-iteration windows from
          ' iteration 50 and stop when the projected count exceeds the remaining budget.
          If P3IncoElasticCorrection And RelativeResidualFree > P3_ENGINEERING_RESIDUAL Then
            If localIteration >= 50 And elWinIter = 0 Then
              elWinRes = RelativeResidualFree: elWinIter = localIteration
            ElseIf elWinIter > 0 And localIteration - elWinIter >= 50 Then
              If localIteration >= P3_INCO_MAX_GLOBAL_ITERATIONS And elWinRes > 0# Then
                elNeed = 1E+30
                If RelativeResidualFree < elWinRes Then
                  elRate = Log(RelativeResidualFree / elWinRes) / CDbl(localIteration - elWinIter)
                  If elRate < 0# Then elNeed = Log(P3_ENGINEERING_RESIDUAL / RelativeResidualFree) / elRate
                End If
                If elNeed > CDbl(P3GlobalIterationLimit(localIteration) - localIteration) And Not NewtonProgressReduction(RelativeResidualFree, elWinRes) Then
                  P6SolverEvent "ELASTIC_SLOW_CONTRACTION", "iterations=" & CStr(localIteration) & ";relres=" & Format$(RelativeResidualFree, "0.000E+00") & ";window_relres=" & Format$(elWinRes, "0.000E+00") & ";projected=" & Format$(elNeed, "0.000E+00")
                  mAccelAttemptFailure = "ELASTIC_STAGNATION"
                  SetAnalysisFailure RESULT_NONCONVERGED, "非関連流れの弾性補正反復の収束速度が不足しています（予測反復数が上限超過）。増分を縮小します。", vbObjectError + 3202, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
                  Exit Do
                End If
              End If
              elWinRes = RelativeResidualFree: elWinIter = localIteration
            End If
          End If
          If femIoMode = "ITER" Or P3GlobalIterationCount <= 12 Then P3TraceIteration "correction"
        End If
P3NextGlobalIteration:
        If (localIteration Mod 10) = 0 And P6ReadSetting("MC_ZERO_PSI_C0_TENSION_APEX", 0#) = 1# Then
          P6SolverEvent "TENSION_APEX_ITERATION", "relative_residual=" & CStr(RelativeResidualFree) & ";correction=" & CStr(correctionRatio) & ";lambda=" & CStr(targetFactor) & ";elastic_correction=" & CStr(P3IncoElasticCorrection)
        End If
      Loop
      mP7Collect = False
      IncrementLogCorrectionRatio correctionRatio, (localIteration > 0)
      If converged Then
        recoveryRatio = StepRecoveryAccepted(localIteration, targetFactor - stageFactor, stepSize, targetFactor, _
          correctionRatio, retryCount, accelerationRetried, boundaryOk, AdaptiveMethodLossThisIncrement())
        AdaptiveEndIncrement True, localIteration, accelerationRetried
        AccelRememberIncrement incrementBase, targetFactor - stageFactor, localIteration, retryCount
        If AccelTrace Then P6SolverEvent "INCREMENT_ACCEPT", "fs=" & Format$(P3CurrentStrengthFactor, "0.000000000000") & ";lambda_start=" & Format$(stageFactor, "0.000000000000") & ";lambda_target=" & Format$(targetFactor, "0.000000000000") & ";delta_lambda=" & Format$(targetFactor - stageFactor, "0.000000000000") & ";iterations=" & CStr(localIteration) & ";retries=" & CStr(retryCount) & ";predictor=" & CStr(predictorUsed) & ";baseline_retry=" & CStr(AccelBaselineRetry) & ";relres=" & Format$(RelativeResidualFree, "0.000E+00")
        FEMIncrementCapture targetFactor
        PlasticLogAccepted
        duMax = 0#
        For i = 0 To lastDof
          If NodeCond(i) = 0 Then
            If Abs(TDisp(i) - P3CommittedDisp(i)) > duMax Then duMax = Abs(TDisp(i) - P3CommittedDisp(i))
          End If
          P3FinalInternalForce(i) = internalForce(i)
          P3CommittedDisp(i) = TDisp(i)
        Next i
        P3CommitMaterialState
        P3SuccessfulIncrementCount = P3SuccessfulIncrementCount + 1
        P6PerfIncrementCount = P6PerfIncrementCount + 1
        P3LastConvergedIncrement = P3SuccessfulIncrementCount
        P3Ls50Pending = False
        P3Ls50Watch = False
        P3AfterCutback = False
        P6RollPush targetFactor, duMax
        If (P3SuccessfulIncrementCount Mod 20) = 0 Then
          P3PerfTrace "INC", stepSize, retryCount, duMax, targetFactor, targetFactor
        Else
          P6PhysWatchIncrement stepSize, duMax, targetFactor
        End If
        If stageId = 2 Then P3LastConvergedLoadFactor = targetFactor
        If stageId = 1 And stageFactor = 0# Then
          If p8Stage Then
            mP8TrialStep = targetFactor
            mP8ShortcutAccepted = (resumeDepth >= 0)
          End If
          If mP7ProbeEnabled Or mP7SearchActive Then P8ReleaseFirstCache
        End If
        stageFactor = targetFactor
        predictStage = False: resumeDepth = -1: missedDepth = -1
        probeStage = False: seedDepth = 0
        retryCount = 0
        If P3IncoElasticCorrection Then
          ' Elastic relaxation needs many cheap iterations even when stable;
          ' Newton's >8-iteration rule would repeatedly halve accepted steps.
          If localIteration <= 30 Then
            stepSize = stepSize * 1.5: logStepAction = "ELASTIC_GROW_1_5"
          ElseIf localIteration <= 100 Then
            logStepAction = "ELASTIC_KEEP"
          ElseIf localIteration <= 300 Then
            stepSize = stepSize * 0.7: logStepAction = "ELASTIC_SHRINK_0_7"
          Else
            stepSize = stepSize * 0.5: logStepAction = "ELASTIC_SHRINK_0_5"
          End If
        Else
          P3AcceptedNewtonStep stepSize, localIteration, recoveryRatio, logStepAction
        End If
        boundedNextStep = StepRecoveryBoundNextStep(stepSize)
        If boundedNextStep < stepSize Then
          stepSize = boundedNextStep
          logStepAction = logStepAction & "|RECOVERY_RESTORE"
        End If
        If stepSize > maximumStep Then
          stepSize = maximumStep
          logStepAction = logStepAction & "|MAX_CAP"
        End If
        If stepSize > 1# - stageFactor And (1# - stageFactor) > 0# Then
          stepSize = 1# - stageFactor
          logStepAction = logStepAction & "|REMAINING_CAP"
        End If
        If stepSize < P3_MIN_STEP_FACTOR Then
          stepSize = P3_MIN_STEP_FACTOR
          logStepAction = logStepAction & "|MIN_FLOOR"
        End If
        StepRecoveryNoteNextStep logStepAction, stepSize
        P3LastSuccessStepSize = stepSize
        ' Cheap iterations alone are not useful if load progress is tiny. Give
        ' full Newton another chance after slow or heavily cut-back successes.
        elasticPreference = P3IncoElasticCorrection And localIteration <= P3_INCO_MAX_GLOBAL_ITERATIONS And P6PhysStep >= 0.05 * baseStepSize
        If P3IncoElasticCorrection And Not elasticPreference Then P6SolverEvent "ELASTIC_CORRECTION_RELEASE", "iterations=" & CStr(localIteration) & ";progress_fraction=" & Format$(P6PhysStep / baseStepSize, "0.000E+00") & ";next_mode=NEWTON"
        If stageFactor >= 1# - 0.000000000001 Then
          IncrementLogFinish True, localIteration, "ACCEPT", -1#, logStepAction & "|STAGE_COMPLETE", ""
        Else
          IncrementLogFinish True, localIteration, "ACCEPT", stepSize, logStepAction, ""
          If progressStage Then
            If Not P3IsFatalFailure() And ResultStatus <> RESULT_MATERIAL_ERROR Then
              If P7ProgressAccept(stageFactor, P6PerfNewtonCount, RelativeResidualFree) Then
                ' The increment was committed. Do not roll it back or emit FINAL_FAILURE.
                If mP7SearchActive And Not mP7CanStop Then
                  ' No lower reference yet, or verifying the lower state itself.
                  P6SolverEvent "P7_SEARCH_CONFIRM", "fs=" & CStr(P3CurrentStrengthFactor) & ";lambda=" & CStr(stageFactor) & ";continue=1"
                Else
                  P7StopAfterCommit stageFactor, correctionRatio
                  Exit Function
                End If
              End If
            End If
          End If
        End If
        If SuppressUserMessages Then SaveP0Progress "p3_" & CStr(stageId) & "_increment_" & CStr(P3SuccessfulIncrementCount)
      Else
        ' This operator belongs to an uncommitted predicted increment. Retry
        ' the accepted history without V1 before declaring a model failure.
        If predictorUsed And Not accelerationRetried And ResultStatus = RESULT_GLOBAL_SINGULAR And Not P3UserCancel And Not P3SearchFatal Then
          If AnalysisErrorNumber = vbObjectError + 3303 Or AnalysisErrorNumber = vbObjectError + 3304 Then
            P6SolverEvent "PREDICTOR_LINEAR_REJECT", "same_target=True;error=" & CStr(AnalysisErrorNumber)
            P3ClearTransientFailure
            P3SrmTrialFailNote = predictorFailureMemo
          End If
        End If
        ' Acceleration failures do not establish SRM FAIL. Retry the same target
        ' from committed history with all optional solver features disabled.
        StepRecoveryFailedAttempt P3AccelFailureReason()
        If earlyDepth <= 1 And Not accelerationRetried And (predictorUsed Or StepRecoveryAttemptProbe() Or StepRecoveryAttemptObserved() Or _
          ((AccelV2a Or AccelV2b Or AccelV4 Or AccelV5) And Not AdaptiveEnabled) Or _
          (AdaptiveEnabled And AdaptiveIncrementUsed())) And Not P3IsFatalFailure() Then
          P6SolverEvent "ACCEL_FALLBACK", "same_increment=True;lambda_start=" & Format$(stageFactor, "0.000000000000") & ";lambda_target=" & Format$(targetFactor, "0.000000000000") & ";predictor=" & CStr(predictorUsed) & ";failure_status=" & ResultStatus & ";failure_error=" & CStr(AnalysisErrorNumber) & ";failure_reason=" & P3AccelFailureReason() & ";line_search_retry=" & CStr(P3LineSearchRetryCorrection) & ";line_search_tries=" & CStr(mLineSearchTries) & ";line_search_material_rejects=" & CStr(mLineSearchMaterialRejects) & ";line_search_best_q=" & Format$(mLineSearchBestQ, "0.000000")
          AdaptiveFailedAttempt
          IncrementLogFinish False, localIteration, "BASELINE_RETRY", stepSize, "RETRY_SAME_TARGET", P3AccelFailureReason()
          accelerationRetried = True
          AccelFallbackCount = AccelFallbackCount + 1
          P3RestoreCommittedMaterialState
          AccelHistoryReady = False: AccelIncrementEligible = False: AccelV2aPreviousIterations = 0: AccelV2aPreviousStep = 0#
          AccelBaselineRetry = True
          P3ClearTransientFailure
          GoTo P3RetrySameIncrement
        End If
        If P3IncoElasticCorrection And Not newtonRetried And Not P3IsFatalFailure() Then
          P6SolverEvent "NEWTON_CORRECTION_RETRY", "fs=" & Format$(P3CurrentStrengthFactor, "0.000000000000") & ";lambda_target=" & Format$(targetFactor, "0.000000000000") & ";elastic_reason=" & P3AccelFailureReason()
          IncrementLogFinish False, localIteration, "NEWTON_RETRY", stepSize, "RETRY_SAME_TARGET", P3AccelFailureReason()
          newtonRetried = True: P3IncoElasticCorrection = False
          accelerationRetried = True: AccelBaselineRetry = True
          P3RestoreCommittedMaterialState
          AccelHistoryReady = False: AccelIncrementEligible = False
          P3ClearTransientFailure
          P3RequestTangentRebuild "NEWTON_CORRECTION_RETRY"
          GoTo P3RetrySameIncrement
        End If
        ' SRM's seed gravity/replay must use the same recovery as its Fs trials.
        If P3FlowPolicyIsInconsistent() And P3SrmEnabled And Not elasticRetried And Not P3IsFatalFailure() Then
          P6SolverEvent "ELASTIC_CORRECTION_RETRY", "fs=" & Format$(P3CurrentStrengthFactor, "0.000000000000") & ";lambda_target=" & Format$(targetFactor, "0.000000000000") & ";newton_reason=" & P3AccelFailureReason()
          IncrementLogFinish False, localIteration, "ELASTIC_RETRY", stepSize, "RETRY_SAME_TARGET", P3AccelFailureReason()
          elasticRetried = True: P3IncoElasticCorrection = True
          accelerationRetried = True: AccelBaselineRetry = True
          P3RestoreCommittedMaterialState
          AccelHistoryReady = False: AccelIncrementEligible = False
          P3ClearTransientFailure
          P3RequestTangentRebuild "ELASTIC_CORRECTION_RETRY"
          GoTo P3RetrySameIncrement
        End If
        elasticPreference = False
        AdaptiveEndIncrement False, localIteration, accelerationRetried
        AccelHistoryReady = False: AccelIncrementEligible = False: AccelV2aPreviousIterations = 0: AccelV2aPreviousStep = 0#
        P3AccelResetAA
        P3RecordRejectedAttempt targetFactor, correctionRatio
        failedStatus = ResultStatus
        failedMessage = AnalysisMessage
        failedError = AnalysisErrorNumber
        failedElement = FailureElement
        failedGauss = FailureGaussPoint
        failedIncrement = CurrentIncrement
        failedIteration = CurrentIteration
        P3RestoreCommittedMaterialState
        P3CopyCommittedDispToTrial
        retryCount = retryCount + 1
        P3RetryCount = P3RetryCount + 1
        P6PerfCutbackCount = P6PerfCutbackCount + 1
        P3PerfTrace "CUTBACK", stepSize, retryCount, 0#, stageFactor, targetFactor
        If SuppressUserMessages Then SaveP0Progress "p3_retry_" & CStr(P3RetryCount)
        If P3UserCancel Or P3SearchFatal Or failedError = 18 Then
          StepRecoveryTerminateWindow
          IncrementLogFinish False, localIteration, "ABORT", -1#, "USER_CANCEL_OR_FATAL", P3AccelFailureReason()
          SetAnalysisFailure failedStatus, failedMessage, failedError, failedElement, failedGauss, failedIncrement, failedIteration
          Exit Function
        End If
        ' A missed hint returns directly to the first untried depth. The
        ' failed probe is skipped when the normal ladder reaches it again.
        If resumeDepth >= 0 And failedStatus = RESULT_NONCONVERGED Then
          missedDepth = retryCount - 1
          retryCount = resumeDepth: resumeDepth = -1
          stepSize = baseStepSize / (2# ^ retryCount)
          P6SolverEvent "P8_BACKFILL", "missed=" & CStr(missedDepth) & ";resume=" & CStr(retryCount)
          GoTo P8NextAttempt
        End If
        If retryCount = missedDepth Then
          retryCount = retryCount + 1
          stepSize = stepSize * 0.5
        End If
        If retryCount + seedDepth > P3_MAX_STEP_RETRIES Or stepSize * 0.5 < P3_MIN_STEP_FACTOR Then
          StepRecoveryTerminateWindow
          IncrementLogFinish False, localIteration, "FINAL_FAILURE", -1#, "RETRY_OR_MIN_STEP_LIMIT", P3AccelFailureReason()
          If failedStatus = RESULT_MATERIAL_ERROR Or failedStatus = RESULT_GLOBAL_SINGULAR Or failedStatus = RESULT_INPUT_ERROR Or failedStatus = RESULT_CAPACITY_ERROR Or failedStatus = RESULT_RUNTIME_ERROR Then
            SetAnalysisFailure failedStatus, failedMessage, failedError, failedElement, failedGauss, failedIncrement, failedIteration
          Else
            If Len(failedMessage) = 0 Then failedMessage = "P3荷重増分が収束せず、最小増分に達しました。"
            SetAnalysisFailure RESULT_NONCONVERGED, failedMessage, vbObjectError + 3203, failedElement, failedGauss, failedIncrement, failedIteration
          End If
          Exit Function
        End If
        If predictStage And stageFactor = 0# Then
          If failedStatus <> RESULT_NONCONVERGED Or failedError <> vbObjectError + 3207 Or _
              localIteration <> P3_MAX_GLOBAL_ITERATIONS Or accelerationRetried Or predictorUsed Or Not boundaryOk Then
            predictStage = False
          ElseIf retryCount = 1 Then
            firstBest = attemptBest: firstEnd = P3FailureResidual
          Else
            predictStage = False
            suggested = P8PredictDepth(firstBest, firstEnd, attemptBest, P3FailureResidual, matched, stepSize)
            If suggested > retryCount Then
              resumeDepth = retryCount: retryCount = suggested
              stepSize = baseStepSize / (2# ^ suggested)
              P6SolverEvent "P8_PREDICT", "depth=" & CStr(suggested) & ";step=" & CStr(stepSize) & ";matched=" & CStr(matched)
              GoTo P8NextAttempt
            End If
          End If
        End If
        If probeStage And stageFactor = 0# And retryCount <= 2 Then
          If earlyDepth > 1 Then
            probeDepth = earlyDepth
          ElseIf failedStatus <> RESULT_NONCONVERGED Or failedError <> vbObjectError + 3207 Or _
             localIteration <> P3_MAX_GLOBAL_ITERATIONS Or accelerationRetried Or predictorUsed Then
            probeStage = False
          ElseIf retryCount = 1 Then
            firstBest = attemptBest
            firstEnd = P3FailureResidual
          ElseIf prefixOk And matched >= 12 And medianRatio >= 1# And localIteration - bestIter >= 6 Then
            ' A full-budget failure must not bypass the history or median guards.
            probeDepth = P7ProbeDepth(firstBest, firstEnd, attemptBest, P3FailureResidual, stepSize)
          End If
          If retryCount = 2 Then
            If probeDepth > P3_MAX_STEP_RETRIES - 1 - seedDepth Then probeDepth = P3_MAX_STEP_RETRIES - 1 - seedDepth
            probeStage = False
            If probeDepth > 1 Then
              mP7ProbeUsed = True
              P6SolverEvent "P7_PROBE", "halvings=" & CStr(probeDepth) & ";best=" & Format$(attemptBest, "0.000E+00") & ";step=" & Format$(stepSize / (2# ^ probeDepth), "0.000E+00")
              stepSize = stepSize / (2# ^ (probeDepth - 1))
              ' Keep the original depth limit. Performance counters count actual work.
              retryCount = retryCount + probeDepth - 1
            End If
          End If
        End If
        stepSize = stepSize * 0.5
P8NextAttempt:
        StepRecoveryCutback stepSize
        IncrementLogFinish False, localIteration, "CUTBACK", stepSize, "CUTBACK", P3AccelFailureReason()
      End If
    Loop
      ' Lock only the stage that completed. The next stage must retain this
      ' accepted load, including when its correction fails or is cut back.
      P3CommitLoadLock (stageId = 1), (stageId = 2)
      If stageId = 1 Then
        gravityRan = True
        P3GravityCommitted = True
      Else
        applyRan = True
      End If
P3NextStage:
  Next stageId
  If P6ConsolActive And Not P3SrmEnabled Then
    If Not P3RunConsolidationSteps(targetForce, incrementBase, internalForce) Then Exit Function
  End If
  If Not gravityRan And Not applyRan Then P3CommitLoadLock False, False
  P3UseNonlinearResidual = True
  P3RunLoadStages = True
End Function

Public Function P3FixedStressTrial(ByRef target() As Double, ByRef incrementBase() As Double, ByRef guess() As Double, ByRef internal() As Double, Optional ByVal coupledTolerance As Double = 0.0000000001) As Boolean
  Dim i As Long, iteration As Long, nextIteration As Long, ratio As Double
  P3RestoreCommittedMaterialState
  P3ClearTransientFailure
  P3ResetFailureDiagnostics
  mAccelAttemptFailure = "": mLineSearchFailure = "": mLineSearchTries = 0: mLineSearchMaterialRejects = 0: mLineSearchBestQ = -1#
  TDisp = guess: UDisp = guess
  ' Enforce the CURRENT time-step's kinematic target before evaluating its
  ' base residual/tangent. The previous accepted boundary can be in equilibrium
  ' but belongs to another load; line search cannot demand descent from it.
  For i = 0 To lastDof
    If NodeCond(i) <> 0 Then TDisp(i) = P3BoundaryDisp(i): UDisp(i) = TDisp(i)
  Next i
  ReDim internal(lastDof)
  P3IncoElasticCorrection = False
  P3ApplyNewtonPolicy "FIXED_STRESS"
  P3ForceRef = 0#
  For i = 0 To lastDof: P3ForceRef = P3ForceRef + target(i) * target(i): Next i
  P3ForceRef = Sqr(P3ForceRef)
  If P3ForceRef < 0.000000000001 Then P3ForceRef = GWCharacteristicForce()
  If P3ForceRef < 0.000000000001 Then P3ForceRef = 0.000000000001
  P3DispRef = P5ModelScale * 0.000001
  If P3DispRef < 0.000000000001 Then P3DispRef = 0.000000000001
  NewtonProgressReset P3BaseGlobalIterationLimit()
  iteration = 0
  Do
    CurrentIteration = iteration: CurrentIncrement = P3SuccessfulIncrementCount + 1
    If Not P3EvaluateTrialState(incrementBase, internal) Then
      mAccelAttemptFailure = "TRIAL_STATE_FAILURE": GoTo Rejected
    End If
    P3UpdateResidualMetrics target, internal
    NewtonProgressRecord iteration, RelativeResidualFree
    P3UpdateBoundaryDispError 1#
    If RelativeResidualFree <= P3_ENGINEERING_RESIDUAL And RelativeResidualFree <= coupledTolerance And P3BoundaryDispSatisfied() Then
      If iteration = 0 Or ratio <= P3_ENGINEERING_CORRECTION Or RelativeResidualFree <= P3_RESIDUAL_TOLERANCE Then
        P3FixedStressTrial = True: Exit Function
      End If
    End If
    If iteration >= P3GlobalIterationLimit(iteration) Then
      mAccelAttemptFailure = "GLOBAL_ITERATION_LIMIT"
      P3SetGlobalBudgetFailure
      GoTo Rejected
    End If
    For i = 0 To lastDof
      Disp(i) = 0#: force(i) = target(i) - internal(i)
      If NodeCond(i) <> 0 Then Disp(i) = P3BoundaryDisp(i) - TDisp(i)
    Next i
    If Not P3RebuildTangentFromSpmat() Then
      mAccelAttemptFailure = "TANGENT_BUILD_FAILURE": GoTo Rejected
    End If
    SetBoundaryCondition
    If Not BandSolver() Then
      mAccelAttemptFailure = "BAND_SOLVE_FAILURE": GoTo Rejected
    End If
    P3GlobalIterationCount = P3GlobalIterationCount + 1: P6PerfNewtonCount = P6PerfNewtonCount + 1
    nextIteration = iteration + 1
    If Not P3AccelApplyCorrection(incrementBase, target, internal, ratio, ResidualNormFree, nextIteration) Then
      CurrentIteration = nextIteration
      If P3UserCancel Then Exit Function
      If Len(mLineSearchFailure) > 0 Then mAccelAttemptFailure = mLineSearchFailure
      GoTo Rejected
    End If
    If P3UserCancel Then Exit Function
    iteration = nextIteration
  Loop
  Exit Function
Rejected:
  P3RecordRejectedAttempt 1#, ratio
End Function

Public Sub P3FixedStressRollback()
  P3RestoreCommittedMaterialState
  P3CopyCommittedDispToTrial
End Sub

Public Sub P3FixedStressAccept(ByRef internal() As Double)
  Dim i As Long
  FEMIncrementCapture 1#
  PlasticLogAccepted
  P3FinalInternalForce = internal: P3CommittedDisp = TDisp
  P3CommitMaterialState
  P3SuccessfulIncrementCount = P3SuccessfulIncrementCount + 1
  P6PerfIncrementCount = P6PerfIncrementCount + 1
  P3LastConvergedIncrement = P3SuccessfulIncrementCount
  P3MaxTrialDisp = 0#
  For i = 0 To lastDof
    If Abs(TDisp(i)) > P3MaxTrialDisp Then P3MaxTrialDisp = Abs(TDisp(i))
  Next i
End Sub

Private Function P3RunConsolidationSteps(ByRef targetForce() As Double, ByRef incrementBase() As Double, ByRef internalForce() As Double) As Boolean
  Dim i As Long, stepId As Long, stepCount As Long, localIteration As Long
  Dim correctionRatio As Double, converged As Boolean
  P3RunConsolidationSteps = False
  stepCount = CLng(P6ReadSetting("CONSOL_NSTEP", 10#))
  If stepCount < 1 Then
    P3RunConsolidationSteps = True
    Exit Function
  End If
  P6ConsolDt = P6ReadSetting("CONSOL_DT", 86400#)
  If P6ConsolDt < 0# Then P6ConsolDt = 0#
  P3BuildTargetForce 0#, 0#, targetForce
  P6BuildBiotCapacity
  P6RebuildBandWithSchur
  For stepId = 1 To stepCount
    P6ConsolStep = stepId
    P6ConsolTime = P6ConsolTime + P6ConsolDt
    P3CopyCommittedDispToTrial
    For i = 0 To lastDof
      incrementBase(i) = P3CommittedDisp(i)
    Next i
    P6UpdateContinuityG
    P3ClearTransientFailure
    localIteration = 0: correctionRatio = 0#: converged = False
    NewtonProgressReset P3BaseGlobalIterationLimit()
    Do
      CurrentIncrement = P3SuccessfulIncrementCount + 1
      CurrentIteration = localIteration
      If Not P3EvaluateTrialState(incrementBase, internalForce) Then Exit Do
      P3UpdateResidualMetrics targetForce, internalForce
      NewtonProgressRecord localIteration, RelativeResidualFree
      If RelativeResidualFree <= P3_ENGINEERING_RESIDUAL Then
        If localIteration = 0 Or correctionRatio <= P3_ENGINEERING_CORRECTION Or RelativeResidualFree <= P3_RESIDUAL_TOLERANCE Then
          converged = True
          Exit Do
        End If
        If localIteration >= 2 Then
          converged = True
          Exit Do
        End If
      End If
      If localIteration >= P3GlobalIterationLimit(localIteration) Then
        SetAnalysisFailure RESULT_NONCONVERGED, "圧密ステップが上限回数に達しました。Ver=" & FEM_BUILD_STAMP & " t=" & Format$(P6ConsolTime, "0.000E+00") & " 相対残差=" & Format$(RelativeResidualFree, "0.000E+00"), vbObjectError + 3202, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
        Exit Do
      End If
      For i = 0 To lastDof
        Disp(i) = 0#
        If NodeCond(i) <> 0 Then Disp(i) = P3BoundaryDisp(i) - TDisp(i)
        force(i) = targetForce(i) - internalForce(i)
      Next i
      SetBoundaryCondition
      If Not BandSolver() Then Exit Do
      P3GlobalIterationCount = P3GlobalIterationCount + 1
      P6PerfNewtonCount = P6PerfNewtonCount + 1
      P3ApplyCorrection correctionRatio
      If correctionRatio > P3MaxCorrection Then P3MaxCorrection = correctionRatio
      localIteration = localIteration + 1
    Loop
    If Not converged Then
      P3RestoreCommittedMaterialState
      P3CopyCommittedDispToTrial
      Exit Function
    End If
    FEMIncrementCapture 1#
    PlasticLogAccepted
    For i = 0 To lastDof
      P3FinalInternalForce(i) = internalForce(i)
      P3CommittedDisp(i) = TDisp(i)
    Next i
    P3CommitMaterialState
    P3SuccessfulIncrementCount = P3SuccessfulIncrementCount + 1
    P6PerfIncrementCount = P6PerfIncrementCount + 1
    P3LastConvergedIncrement = P3SuccessfulIncrementCount
    If SuppressUserMessages Then SaveP0Progress "consol_step_" & CStr(stepId)
  Next stepId
  P6MaxPressure = 0#
  If P6PressureCount > 0 Then
    For i = 0 To P6PressureCount - 1
      If Abs(P6Pressure(i)) > P6MaxPressure Then P6MaxPressure = Abs(P6Pressure(i))
    Next i
  End If
  P3RunConsolidationSteps = True
End Function

Public Function P3NormalizeStageKind(ByVal rawKind As String) As String
  Dim kindText As String
  kindText = UCase$(Trim$(rawKind))
  If kindText = "自重" Or kindText = "GRAVITY" Or kindText = "WEIGHT" Then
    P3NormalizeStageKind = "GRAVITY"
  ElseIf kindText = "載荷" Or kindText = "APPLY" Or kindText = "LOAD" Or kindText = "DISP" Then
    P3NormalizeStageKind = "APPLY"
  ElseIf kindText = "除荷" Or kindText = "UNLOAD" Then
    P3NormalizeStageKind = "UNLOAD"
  ElseIf kindText = "強度低減" Or kindText = "SRM" Or kindText = "FS" Then
    P3NormalizeStageKind = "SRM"
  ElseIf kindText = "BIRTH" Or kindText = "誕生" Or kindText = "盛土" Then
    P3NormalizeStageKind = "BIRTH"
  ElseIf kindText = "DEATH" Or kindText = "死滅" Or kindText = "掘削" Or kindText = "KILL" Then
    P3NormalizeStageKind = "DEATH"
  ElseIf kindText = "K0_INIT" Or kindText = "初期応力K0" Then
    P3NormalizeStageKind = "K0_INIT"
  ElseIf kindText = "REFERENCE_U" Or kindText = "変位基準設定" Then
    P3NormalizeStageKind = "REFERENCE_U"
  ElseIf kindText = "RESET_U" Or kindText = "変位リセット" Then
    P3NormalizeStageKind = "RESET_U"
  ElseIf kindText = "RESET_STRESS" Or kindText = "応力リセット" Then
    P3NormalizeStageKind = "RESET_STRESS"
  ElseIf kindText = "MATSET" Or kindText = "材料変更" Then
    P3NormalizeStageKind = "MATSET"
  Else
    P3NormalizeStageKind = kindText
  End If
End Function

Private Sub P3LoadStagePlan()
  Dim ws As Worksheet, lastRow As Long, rowNo As Long, kindText As String
  Dim enabledValue As Double
  Dim planText As String
  P3SrmEnabled = False
  P3PlanHasGravity = True
  P3PlanHasApply = True
  P3StagePlanText = "GRAVITY+APPLY"
  P3StageN = 0
  On Error Resume Next
  Set ws = ThisWorkbook.Worksheets("ステージ")
  On Error GoTo 0
  If ws Is Nothing Then Exit Sub
  lastRow = ws.cells(ws.rows.count, 1).End(xlUp).row
  If lastRow < 2 Then Exit Sub
  ReDim P3StageKind(1 To lastRow)
  ReDim P3StageId(1 To lastRow)
  ReDim P3StageGroup(1 To lastRow)
  ReDim P3StageParam(1 To lastRow)
  ReDim P3StageOn(1 To lastRow)
  For rowNo = 2 To lastRow
    kindText = P3NormalizeStageKind(CStr(ws.cells(rowNo, 2).value2))
    If Len(kindText) = 0 Then GoTo NextStageRow
    enabledValue = 0#
    If IsNumeric(ws.cells(rowNo, 5).value2) Then enabledValue = CDbl(ws.cells(rowNo, 5).value2)
    P3StageN = P3StageN + 1
    P3StageKind(P3StageN) = kindText
    If IsNumeric(ws.cells(rowNo, 1).value2) Then
      P3StageId(P3StageN) = CLng(val(CStr(ws.cells(rowNo, 1).value2)))
    Else
      P3StageId(P3StageN) = P3StageN
    End If
    If P3StageId(P3StageN) <= 0 Then P3StageId(P3StageN) = P3StageN
    P3StageGroup(P3StageN) = Trim$(CStr(ws.cells(rowNo, 3).value2))
    P3StageParam(P3StageN) = Trim$(CStr(ws.cells(rowNo, 4).value2))
    P3StageOn(P3StageN) = (enabledValue <> 0#)
    If P3StageOn(P3StageN) Then
      If kindText <> "GRAVITY" And kindText <> "APPLY" And kindText <> "LOAD" And kindText <> "UNLOAD" And kindText <> "SRM" And kindText <> "BIRTH" And kindText <> "DEATH" And kindText <> "RESET_U" And kindText <> "RESET_STRESS" And kindText <> "MATSET" And kindText <> "WATER" And kindText <> "WAIT" And kindText <> "REFERENCE_U" And kindText <> "K0_INIT" Then
        SetAnalysisFailure RESULT_INPUT_ERROR, "未対応のステージ種別です。行=" & CStr(rowNo) & " 種別=" & kindText, vbObjectError + 3233, -1, -1, CurrentIncrement, CurrentIteration
        Exit Sub
      End If
      If Len(planText) > 0 Then planText = planText & "+"
      planText = planText & kindText
      If kindText = "SRM" Then P3SrmEnabled = True
    End If
NextStageRow:
  Next rowNo
  If P3StageN = 0 Then Exit Sub
  P3FlagsFromPrefix P3StageN
  If Len(planText) > 0 Then P3StagePlanText = planText
End Sub

Private Sub P3FlagsFromPrefix(ByVal lastIndex As Long)
  Dim i As Long
  P3PlanHasGravity = False
  P3PlanHasApply = False
  If lastIndex > P3StageN Then lastIndex = P3StageN
  If lastIndex < 0 Then lastIndex = 0
  P3ActivePrefix = lastIndex
  For i = 1 To lastIndex
    If P3StageOn(i) Then
      If P3StageKind(i) = "GRAVITY" Or P3StageKind(i) = "WATER" Or P3StageKind(i) = "K0_INIT" Then P3PlanHasGravity = True
      If P3StageKind(i) = "APPLY" Or P3StageKind(i) = "LOAD" Then P3PlanHasApply = True
    End If
  Next i
  If P3StageN = 0 Then
    P3PlanHasGravity = True
    P3PlanHasApply = True
  End If
End Sub

Private Function P3StageGroupHitsMaterial(ByVal groupText As String, ByVal materialId As Long) As Boolean
  Dim token As String
  token = Trim$(groupText)
  If Len(token) = 0 Then
    P3StageGroupHitsMaterial = True
    Exit Function
  End If
  If Not IsNumeric(token) Then
    P3StageGroupHitsMaterial = True
    Exit Function
  End If
  P3StageGroupHitsMaterial = (CLng(val(token)) = materialId)
End Function

Private Function P3MaterialNetLoaded(ByVal materialId As Long) As Boolean
  Dim i As Long, lastIndex As Long, loaded As Boolean, sawLoad As Boolean
  If P3StageN <= 0 Then
    P3MaterialNetLoaded = True
    Exit Function
  End If
  lastIndex = P3ActivePrefix
  If lastIndex <= 0 Then lastIndex = P3StageN
  loaded = False
  For i = 1 To lastIndex
    If Not P3StageOn(i) Then GoTo NextNetRow
    If P3StageKind(i) = "APPLY" Or P3StageKind(i) = "LOAD" Then
      If P3StageGroupHitsMaterial(P3StageGroup(i), materialId) Then
        loaded = True
        sawLoad = True
      End If
    ElseIf P3StageKind(i) = "UNLOAD" Then
      If P3StageGroupHitsMaterial(P3StageGroup(i), materialId) Then
        loaded = False
        sawLoad = True
      End If
    End If
NextNetRow:
  Next i
  If sawLoad Then
    P3MaterialNetLoaded = loaded
  Else
    P3MaterialNetLoaded = False
  End If
End Function

Public Function P3ResultStageNumber() As Long
  Dim i As Long, n As Long
  If P3LastCompletedStage > 0 Then
    P3ResultStageNumber = P3LastCompletedStage
    Exit Function
  End If
  n = 0
  For i = 1 To P3StageN
    If P3StageOn(i) Then n = i
  Next i
  If n <= 0 Then n = 1
  P3ResultStageNumber = n
End Function

Private Function P3FirstSrmIndex() As Long
  Dim i As Long
  P3FirstSrmIndex = 0
  For i = 1 To P3StageN
    If P3StageOn(i) And P3StageKind(i) = "SRM" Then
      P3FirstSrmIndex = i
      Exit Function
    End If
  Next i
End Function

Private Function P3HasStageAfter(ByVal stageIndex As Long) As Boolean
  Dim i As Long
  P3HasStageAfter = False
  For i = stageIndex + 1 To P3StageN
    If P3StageOn(i) Then
      P3HasStageAfter = True
      Exit Function
    End If
  Next i
End Function

Private Sub P3ResetStageResultSheet()
  Dim ws As Worksheet, lastRow As Long
  On Error Resume Next
  Set ws = ThisWorkbook.Worksheets("ステージ結果")
  On Error GoTo 0
  If ws Is Nothing Then Exit Sub
  lastRow = ws.cells(ws.rows.count, 1).End(xlUp).row
  If lastRow < 2 Then lastRow = 2
  ws.range(ws.cells(2, 1), ws.cells(lastRow, 10)).ClearContents
  P3StageResultRow = 1
End Sub

Private Sub P3LogStageResult(ByVal stageNo As Long, ByVal kindText As String, ByVal groupText As String, ByVal okFlag As Boolean, ByVal factorValue As Double, ByVal messageText As String, Optional ByVal exportCheckpoint As Boolean = True)
  Dim ws As Worksheet
  If P3ReplayQuiet Then Exit Sub
  p3StageResultLogged = True
  On Error Resume Next
  Set ws = ThisWorkbook.Worksheets("ステージ結果")
  On Error GoTo 0
  If Not ws Is Nothing Then
    P3StageResultRow = P3StageResultRow + 1
    ws.cells(P3StageResultRow, 1).value2 = stageNo
    ws.cells(P3StageResultRow, 2).value2 = kindText
    ws.cells(P3StageResultRow, 3).value2 = groupText
    If okFlag Then
      ws.cells(P3StageResultRow, 4).value2 = "PASS"
    Else
      ws.cells(P3StageResultRow, 4).value2 = "FAIL"
    End If
    ws.cells(P3StageResultRow, 5).value2 = factorValue
    ws.cells(P3StageResultRow, 6).value2 = P3MaxTrialDisp
    ws.cells(P3StageResultRow, 7).value2 = P6ReactionSumX
    ws.cells(P3StageResultRow, 8).value2 = P6ReactionSumY
    ws.cells(P3StageResultRow, 9).value2 = P3SrmTrialCount
    ws.cells(P3StageResultRow, 10).value2 = messageText
  End If
  If stageNo > 0 And okFlag Then P3LastCompletedStage = stageNo
  If exportCheckpoint Then FEMIoExportStage stageNo, kindText, okFlag
End Sub

Private Function P3LoadingSheetHasAction() As Boolean
  Dim ws As Worksheet, lastRow As Long, rowNo As Long
  Dim kindText As String, valueText As Double
  P3LoadingSheetHasAction = False
  On Error Resume Next
  Set ws = ThisWorkbook.Worksheets("載荷")
  On Error GoTo 0
  If ws Is Nothing Then Exit Function
  If UCase$(Trim$(CStr(ws.cells(1, 1).value2))) <> "材料番号" And UCase$(Trim$(CStr(ws.cells(1, 1).value2))) <> "グループ" Then Exit Function
  lastRow = ws.cells(ws.rows.count, 1).End(xlUp).row
  For rowNo = 2 To lastRow
    kindText = UCase$(Trim$(CStr(ws.cells(rowNo, 4).value2)))
    If kindText = "FIX" Or kindText = "DISP" Then
      P3LoadingSheetHasAction = True
      Exit Function
    End If
    If kindText = "FORCE" Then
      P3LoadingSheetHasAction = True
      Exit Function
    End If
  Next rowNo
End Function

Private Function P3ParsePositiveNodeId(ByVal selectorText As String, ByRef nodeId As Long) As Boolean
  Dim token As String, i As Long, ch As String, d As Double
  nodeId = 0
  token = Trim$(selectorText)
  If Len(token) = 0 Then Exit Function
  For i = 1 To Len(token)
    ch = mid$(token, i, 1)
    If ch < "0" Or ch > "9" Then Exit Function
  Next i
  d = CDbl(token)
  If d < 1# Or d > 2147483647# Or d <> Fix(d) Then Exit Function
  nodeId = CLng(d)
  P3ParsePositiveNodeId = True
End Function

Private Function P3NodeMatchesSelector(ByVal originalNode As Long, ByVal selectorText As String, ByVal xmin As Double, ByVal xmax As Double, ByVal ymin As Double, ByVal ymax As Double) As Boolean
  Dim token As String, boxParts() As String, bx1 As Double, by1 As Double, bx2 As Double, by2 As Double
  Dim nodeX As Double, nodeY As Double, tol As Double, explicitNodeId As Long
  P3NodeMatchesSelector = False
  token = UCase$(Trim$(selectorText))
  If originalNode < LBound(x) Or originalNode > UBound(x) Then Exit Function
  nodeX = x(originalNode): nodeY = y(originalNode)
  tol = 0.000000001 * (Abs(xmax - xmin) + Abs(ymax - ymin) + 1#)
  If P3ParsePositiveNodeId(token, explicitNodeId) Then
    If explicitNodeId = originalNode + 1 Then P3NodeMatchesSelector = True
    Exit Function
  End If
  If IsNumeric(token) Then Exit Function
  If token = "TOP" Then
    P3NodeMatchesSelector = (Abs(nodeY - ymax) <= tol)
  ElseIf token = "BOTTOM" Then
    P3NodeMatchesSelector = (Abs(nodeY - ymin) <= tol)
  ElseIf token = "LEFT" Then
    P3NodeMatchesSelector = (Abs(nodeX - xmin) <= tol)
  ElseIf token = "RIGHT" Then
    P3NodeMatchesSelector = (Abs(nodeX - xmax) <= tol)
  ElseIf left$(token, 4) = "BOX:" Then
    boxParts = Split(mid$(token, 5), ",")
    If UBound(boxParts) >= 3 Then
      bx1 = CDbl(val(boxParts(0))): by1 = CDbl(val(boxParts(1)))
      bx2 = CDbl(val(boxParts(2))): by2 = CDbl(val(boxParts(3)))
      If nodeX >= bx1 - tol And nodeX <= bx2 + tol And nodeY >= by1 - tol And nodeY <= by2 + tol Then P3NodeMatchesSelector = True
    End If
  End If
End Function

Private Function P3NodeInBox(ByVal originalNode As Long, ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double) As Boolean
  Dim nodeX As Double, nodeY As Double, leftX As Double, rightX As Double, bottomY As Double, topY As Double, tol As Double
  P3NodeInBox = False
  If originalNode < LBound(x) Or originalNode > UBound(x) Then Exit Function
  nodeX = x(originalNode): nodeY = y(originalNode)
  If x1 < x2 Then leftX = x1: rightX = x2 Else leftX = x2: rightX = x1
  If y1 < y2 Then bottomY = y1: topY = y2 Else bottomY = y2: topY = y1
  tol = 0.000000001 * (Abs(rightX - leftX) + Abs(topY - bottomY) + 1#)
  P3NodeInBox = (nodeX >= leftX - tol And nodeX <= rightX + tol And nodeY >= bottomY - tol And nodeY <= topY + tol)
End Function

Private Function P3NodeOnMaterial(ByVal originalNode As Long, ByVal materialId As Long) As Boolean
  Dim elementId As Long, j As Long, freeNode As Long
  P3NodeOnMaterial = False
  If P3LoadIndexReady And P3LoadIndexActiveGen = P3ActiveSetGen Then
    If originalNode >= 0 And originalNode <= P3LoadIndexNodeN And materialId >= 0 And materialId <= P3LoadIndexMatN Then
      P3NodeOnMaterial = P3NodeOnMatCache(originalNode, materialId)
    End If
    Exit Function
  End If
  If originalNode < LBound(FEMFreeNodeMap) Or originalNode > UBound(FEMFreeNodeMap) Then Exit Function
  freeNode = FEMFreeNodeMap(originalNode)
  If freeNode < 0 Then Exit Function
  freeNode = P6GetInternalFreeNode(freeNode)
  If freeNode < 0 Then Exit Function
  If materialId <= 0 Then
    P3NodeOnMaterial = True
    Exit Function
  End If
  If materialId > NumberOfMaterial Then Exit Function
  For elementId = 0 To NumberOfElement - 1
    If Not P3IsElementActive(elementId) Then GoTo NextNodeMaterialElement
    If Elem(elementId).MatNo = materialId - 1 Then
      For j = 0 To 7
        If Elem(elementId).node(j) = freeNode Then
          P3NodeOnMaterial = True
          Exit Function
        End If
      Next j
    End If
NextNodeMaterialElement:
  Next elementId
End Function

Private Sub P3BuildLoadIndex()
  Dim orig As Long, elementId As Long, j As Long, materialId As Long
  Dim freeNode As Long, origFree As Long, origNode As Long
  Dim invFree() As Long
  If NumberOfNode < 1 Then
    P3LoadIndexReady = False
    Exit Sub
  End If
  ReDim P3NodeOnMatCache(0 To NumberOfNode - 1, 0 To NumberOfMaterial)
  For orig = 0 To NumberOfNode - 1
    P3NodeOnMatCache(orig, 0) = True
  Next orig
  If NumberOfFreeNode >= 1 Then
    ReDim invFree(0 To NumberOfFreeNode - 1)
    For orig = 0 To NumberOfFreeNode - 1
      invFree(orig) = -1
    Next orig
    For orig = 0 To NumberOfNode - 1
      On Error Resume Next
      freeNode = FEMFreeNodeMap(orig)
      If Err.number = 0 Then
        If freeNode >= 0 And freeNode <= UBound(invFree) Then invFree(freeNode) = orig
      End If
      Err.Clear
      On Error GoTo 0
    Next orig
    For elementId = 0 To NumberOfElement - 1
      If P3IsElementActive(elementId) Then
        materialId = Elem(elementId).MatNo + 1
        If materialId >= 1 And materialId <= NumberOfMaterial Then
          For j = 0 To 7
            origFree = P6GetOriginalFreeNode(Elem(elementId).node(j))
            origNode = -1
            If origFree >= 0 And origFree <= UBound(invFree) Then origNode = invFree(origFree)
            If origNode >= 0 And origNode <= NumberOfNode - 1 Then
              P3NodeOnMatCache(origNode, materialId) = True
            End If
          Next j
        End If
      End If
    Next elementId
  End If
  P3LoadIndexNodeN = NumberOfNode - 1
  P3LoadIndexMatN = NumberOfMaterial
  P3LoadIndexActiveGen = P3ActiveSetGen
  P3LoadIndexReady = True
End Sub

Private Function P3NodeOnMaterialUncached(ByVal originalNode As Long, ByVal materialId As Long) As Boolean
  Dim elementId As Long, j As Long, freeNode As Long
  P3NodeOnMaterialUncached = False
  If originalNode < LBound(FEMFreeNodeMap) Or originalNode > UBound(FEMFreeNodeMap) Then Exit Function
  freeNode = FEMFreeNodeMap(originalNode)
  If freeNode < 0 Then Exit Function
  freeNode = P6GetInternalFreeNode(freeNode)
  If freeNode < 0 Then Exit Function
  If materialId <= 0 Then
    P3NodeOnMaterialUncached = True
    Exit Function
  End If
  If materialId > NumberOfMaterial Then Exit Function
  For elementId = 0 To NumberOfElement - 1
    If P3IsElementActive(elementId) Then
      If Elem(elementId).MatNo = materialId - 1 Then
        For j = 0 To 7
          If Elem(elementId).node(j) = freeNode Then
            P3NodeOnMaterialUncached = True
            Exit Function
          End If
        Next j
      End If
    End If
  Next elementId
End Function

Private Sub P3OverlayLoadingSheet(Optional ByVal loadingSet As String = "")
  Dim ws As Worksheet, lastRow As Long, rowNo As Long, orig As Long, freeNode As Long, dofId As Long
  Dim kindText As String, dirText As String, selectorText As String, groupText As String
  Dim selectedDofs As Object, matched As Long
  Dim xmin As Double, xmax As Double, ymin As Double, ymax As Double, loadValue As Double
  Dim materialId As Long, hasBound As Boolean, i As Long
  Dim t0 As Double, checkedValue As Double
  Dim errNum As Long, errSrc As String, errDesc As String
  t0 = Timer
  On Error Resume Next
  Set ws = ThisWorkbook.Worksheets("載荷")
  Err.Clear
  On Error GoTo LoadFail
  Set selectedDofs = CreateObject("Scripting.Dictionary")
  If lastDof >= 0 Then
    If Len(loadingSet) > 0 Then
      NodeCond = P3CommittedNodeCond: P3BoundaryDisp = P3CommittedBoundaryDisp: P3AppliedForce = P3LockedApplied
    Else
      P3RestoreSupportBoundary
      ReDim P3AppliedForce(lastDof)
    End If
  End If
  If ws Is Nothing Then GoTo LoadDone
  If Not P3LoadingSheetHasAction() Then GoTo LoadDone
  If Not P3LoadIndexReady Or P3LoadIndexActiveGen <> P3ActiveSetGen Then P3BuildLoadIndex
  lastRow = ws.cells(ws.rows.count, 1).End(xlUp).row
  Dim selToken As String, explicitNodeId As Long
  For rowNo = 2 To lastRow
    If Trim$(CStr(ws.cells(rowNo, 11).value2)) <> loadingSet Then GoTo NextValidateRow
    groupText = Trim$(CStr(ws.cells(rowNo, 1).value2))
    If left$(groupText, 1) = "(" Then GoTo NextValidateRow
    kindText = UCase$(Trim$(CStr(ws.cells(rowNo, 4).value2)))
    If kindText <> "DISP" And kindText <> "FORCE" And kindText <> "FIX" Then GoTo NextValidateRow
    If Len(loadingSet) = 0 Then
      materialId = 0
      If IsNumeric(groupText) Then materialId = CLng(val(groupText))
      If Not P3MaterialNetLoaded(materialId) Then GoTo NextValidateRow
    End If
    selectorText = CStr(ws.cells(rowNo, 2).value2)
    selToken = UCase$(Trim$(selectorText))
    If selToken <> "TOP" And selToken <> "BOTTOM" And selToken <> "LEFT" And selToken <> "RIGHT" _
       And selToken <> "BOX" And left$(selToken, 4) <> "BOX:" Then
      If IsNumeric(selToken) Then
        If Not P3ParsePositiveNodeId(selectorText, explicitNodeId) Then
          SetAnalysisFailure RESULT_INPUT_ERROR, "載荷シートの節点指定は正の整数で指定してください。行=" & CStr(rowNo) & " 指定=" & selectorText, vbObjectError + 3233, -1, -1, CurrentIncrement, CurrentIteration
          Err.Raise vbObjectError + 3233, "FEM.P3OverlayLoadingSheet", AnalysisMessage
        End If
      End If
    End If
NextValidateRow:
  Next rowNo
  For rowNo = 2 To lastRow
    If Trim$(CStr(ws.cells(rowNo, 11).value2)) <> loadingSet Then GoTo NextLoadRow
    groupText = Trim$(CStr(ws.cells(rowNo, 1).value2))
    If left$(groupText, 1) = "(" Then GoTo NextLoadRow
    selectorText = CStr(ws.cells(rowNo, 2).value2)
    dirText = UCase$(Trim$(CStr(ws.cells(rowNo, 3).value2)))
    kindText = UCase$(Trim$(CStr(ws.cells(rowNo, 4).value2)))
    loadValue = 0#
    If IsNumeric(ws.cells(rowNo, 5).value2) Then loadValue = CDbl(ws.cells(rowNo, 5).value2)
    If kindText <> "DISP" And kindText <> "FORCE" And kindText <> "FIX" Then
      If Len(loadingSet) > 0 Then FSCoupledInputError "載荷セットの種別はDISP/FORCE/FIXです。行=" & CStr(rowNo)
      GoTo NextLoadRow
    End If
    If Len(loadingSet) > 0 Then
      If kindText <> "FIX" Then loadValue = FSNumber(ws.cells(rowNo, 5).value2, "載荷セットの指定値")
      checkedValue = FSNumber(groupText, "載荷セットの材料番号")
      If checkedValue < 1 Or checkedValue > NumberOfMaterial Or checkedValue <> Fix(checkedValue) Then FSCoupledInputError "載荷セットの材料番号が範囲外です。"
      If UCase$(Trim$(selectorText)) = "BOX" Then
        For i = 6 To 9
          checkedValue = FSNumber(ws.cells(rowNo, i).value2, "BOXの座標")
        Next i
      End If
    End If
    If dirText <> "X" And dirText <> "Y" Then
      Err.Raise vbObjectError + 3232, "FEM.P3OverlayLoadingSheet", "載荷の方向はXまたはYです。行=" & CStr(rowNo) & " 値=" & dirText
    End If
    materialId = 0
    If IsNumeric(groupText) Then materialId = CLng(val(groupText))
    If Len(loadingSet) = 0 Then
      If Not P3MaterialNetLoaded(materialId) Then GoTo NextLoadRow
    End If
    hasBound = False
    For orig = 0 To NumberOfNode - 1
      If P3NodeOnMaterial(orig, materialId) Then
        If Not hasBound Then
          xmin = x(orig): xmax = x(orig): ymin = y(orig): ymax = y(orig)
          hasBound = True
        Else
          If x(orig) < xmin Then xmin = x(orig)
          If x(orig) > xmax Then xmax = x(orig)
          If y(orig) < ymin Then ymin = y(orig)
          If y(orig) > ymax Then ymax = y(orig)
        End If
      End If
    Next orig
    If Not hasBound Then GoTo NextLoadRow
    For orig = 0 To NumberOfNode - 1
      freeNode = FEMFreeNodeMap(orig)
      If freeNode < 0 Then GoTo NextOrig
    If Not P3NodeOnMaterial(orig, materialId) Then GoTo NextOrig
    If UCase$(Trim$(selectorText)) = "BOX" Then
      If Not P3NodeInBox(orig, CDbl(val(CStr(ws.cells(rowNo, 6).value2))), CDbl(val(CStr(ws.cells(rowNo, 7).value2))), CDbl(val(CStr(ws.cells(rowNo, 8).value2))), CDbl(val(CStr(ws.cells(rowNo, 9).value2)))) Then GoTo NextOrig
    Else
      If Not P3NodeMatchesSelector(orig, selectorText, xmin, xmax, ymin, ymax) Then GoTo NextOrig
    End If
      dofId = P6GetInternalFreeNode(freeNode) * 2
      If dirText = "Y" Then dofId = dofId + 1
      If dofId < 0 Or dofId > lastDof Then GoTo NextOrig
      If Len(loadingSet) > 0 Then
        If Not selectedDofs.Exists(CStr(dofId)) Then
          selectedDofs.Add CStr(dofId), True
          P3AppliedForce(dofId) = 0#
          NodeCond(dofId) = P3SupportNodeCond(dofId): P3BoundaryDisp(dofId) = P3SupportBoundaryDisp(dofId)
        End If
        matched = matched + 1
      End If
      If kindText = "FORCE" Then
        P3AppliedForce(dofId) = P3AppliedForce(dofId) + loadValue
      Else
        NodeCond(dofId) = 1
        If kindText = "FIX" Then
          P3BoundaryDisp(dofId) = 0#
        Else
          P3BoundaryDisp(dofId) = loadValue
        End If
      End If
NextOrig:
    Next orig
NextLoadRow:
  Next rowNo
  If Len(loadingSet) > 0 And matched = 0 Then Err.Raise vbObjectError + 8120, , "載荷セットに有効な対象節点がありません。セット=" & loadingSet
  GoTo LoadDone
LoadFail:
  errNum = Err.number
  errSrc = Err.source
  errDesc = Err.description
  Resume LoadDone
LoadDone:
  On Error GoTo 0
  P3BumpConstraintGeneration
  P6ProfLoadMs = P6ProfLoadMs + P6ElapsedMs(t0)
  If errNum <> 0 Then Err.Raise errNum, errSrc, errDesc
End Sub

Private Function P3PlanWantsKind(ByVal kindName As String) As Boolean
  If kindName = "GRAVITY" Then
    If P3StagePlanText = vbNullString Then
      P3PlanWantsKind = True
    Else
      P3PlanWantsKind = P3PlanHasGravity
    End If
  ElseIf kindName = "APPLY" Then
    If P3StagePlanText = vbNullString Then
      P3PlanWantsKind = True
    Else
      P3PlanWantsKind = P3PlanHasApply
    End If
  Else
    P3PlanWantsKind = False
  End If
End Function

Private Sub P3CaptureSrmSuccessSnapshot(ByVal strengthFactor As Double)
  Dim i As Long, k As Long, im As Long, gp As Long
  If NumberOfElement < 1 Or lastDof < 0 Then
    P3SrmSnapReady = False
    Exit Sub
  End If
  P3EnsureSrmSnapWorkspace
  For k = 0 To NumberOfElement - 1
    For im = 0 To 3
      For i = 0 To 16
        P3SrmSnapStmat(i, im, k) = Elem(k).Stmat(i, im)
        P3SrmSnapMStmat(i, im, k) = Elem(k).mStmat(i, im)
      Next i
    Next im
    For gp = 0 To 2
      P3SrmSnapJointContact(gp, k) = Elem(k).JointContact(gp)
    Next gp
  Next k
  For i = 0 To lastDof
    P3SrmSnapTDisp(i) = TDisp(i)
    P3SrmSnapUDisp(i) = UDisp(i)
    P3SrmSnapCommittedDisp(i) = P3CommittedDisp(i)
    P3SrmSnapInternal(i) = P3FinalInternalForce(i)
  Next i
  PlasticLogCaptureSuccess
  P3SrmSnapCommittedPlasticStrain = P3CommittedPlasticStrain
  P3SrmSnapCommittedPlasticMultiplier = P3CommittedPlasticMultiplier
  P3SrmSnapCommittedYieldFunction = P3CommittedYieldFunction
  P3SrmSnapCommittedYielded = P3CommittedYielded
  P3SrmSnapCommittedPrincipalStress = P3CommittedPrincipalStress
  P3SrmSnapCommittedSpmat = P3CommittedSpmat
  P3SrmSnapCommittedDpmat = P3CommittedDpmat
  P3SrmSnapCommittedSpmatValid = P3CommittedSpmatValid
  P3SrmSnapActivePlastic = P3ActivePlasticPoint
  P3SrmSnapActiveCount = P3ActivePlasticPointCount
  P3SrmSnapSuccessInc = P3SuccessfulIncrementCount
  P3SrmSnapLastInc = P3LastConvergedIncrement
  P3SrmSnapLastLoad = P3LastConvergedLoadFactor
  P3SrmSnapMaxDisp = 0#
  For i = 0 To lastDof
    If Abs(TDisp(i)) > P3SrmSnapMaxDisp Then P3SrmSnapMaxDisp = Abs(TDisp(i))
  Next i
  P3SrmSnapMaxCorr = P3MaxCorrection
  P3SrmSnapRelRes = RelativeResidualFree
  P3SrmSnapResFull = ResidualNormFull
  P3SrmSnapResFree = ResidualNormFree
  P3SrmSnapMaxAbsRes = MaxAbsResidualFree
  P3SrmSnapEnergy = EnergyError
  P3SrmSnapRx = P6ReactionSumX
  P3SrmSnapRy = P6ReactionSumY
  P3SrmSnapInc = CurrentIncrement
  P3SrmSnapIter = CurrentIteration
  P3SrmSnapFs = strengthFactor
  P3SrmSnapPrefix = P3ActivePrefix
  If NumberOfElement >= 1 Then
    For k = 0 To NumberOfElement - 1
      P3SrmSnapActive(k) = P3IsElementActive(k)
    Next k
  End If
  For i = 0 To lastDof
    P3SrmSnapNodeCond(i) = NodeCond(i)
    P3SrmSnapBoundaryDisp(i) = P3BoundaryDisp(i)
    If UBound(P3AppliedForce) >= lastDof Then P3SrmSnapApplied(i) = P3AppliedForce(i)
    If UBound(P3SelfWeightForce) >= lastDof Then P3SrmSnapSelfWeight(i) = P3SelfWeightForce(i)
    On Error Resume Next
    P3SrmSnapLockedSelf(i) = P3LockedSelfWeight(i)
    P3SrmSnapLockedApplied(i) = P3LockedApplied(i)
    On Error GoTo 0
  Next i
  FEMIncrementSnapshot
  Set mSrmWaterState = GWCaptureSrmState()
  P3SrmSnapReady = True
End Sub

Private Function P3RestoreSrmSuccessSnapshot() As Boolean
  Dim i As Long, k As Long, im As Long, gp As Long
  P3RestoreSrmSuccessSnapshot = False
  If Not P3SrmSnapReady Then Exit Function
  If NumberOfElement < 1 Or lastDof < 0 Then Exit Function
  If Not P3SetMaterialForStrengthFactor(P3SrmSnapFs) Then Exit Function
  For i = 0 To lastDof
    TDisp(i) = P3SrmSnapTDisp(i)
    UDisp(i) = P3SrmSnapUDisp(i)
    P3CommittedDisp(i) = P3SrmSnapCommittedDisp(i)
    P3FinalInternalForce(i) = P3SrmSnapInternal(i)
    Disp(i) = 0#
  Next i
  PlasticLogRestoreSuccess
  P3CommittedPlasticStrain = P3SrmSnapCommittedPlasticStrain
  P3CommittedPlasticMultiplier = P3SrmSnapCommittedPlasticMultiplier
  P3CommittedYieldFunction = P3SrmSnapCommittedYieldFunction
  P3CommittedYielded = P3SrmSnapCommittedYielded
  P3CommittedPrincipalStress = P3SrmSnapCommittedPrincipalStress
  P3CommittedSpmat = P3SrmSnapCommittedSpmat
  P3CommittedDpmat = P3SrmSnapCommittedDpmat
  P3CommittedSpmatValid = P3SrmSnapCommittedSpmatValid
  P3ActivePlasticPoint = P3SrmSnapActivePlastic
  P3ActivePlasticPointCount = P3SrmSnapActiveCount
  P3SuccessfulIncrementCount = P3SrmSnapSuccessInc
  P3LastConvergedIncrement = P3SrmSnapLastInc
  P3LastConvergedLoadFactor = P3SrmSnapLastLoad
  P3CurrentStrengthFactor = P3SrmSnapFs
  FSS = P3SrmSnapFs
  P3SrmLower = P3SrmSnapFs
  P3MaxTrialDisp = P3SrmSnapMaxDisp
  P3MaxCorrection = P3SrmSnapMaxCorr
  RelativeResidualFree = P3SrmSnapRelRes
  ResidualNormFull = P3SrmSnapResFull
  ResidualNormFree = P3SrmSnapResFree
  MaxAbsResidualFree = P3SrmSnapMaxAbsRes
  EnergyError = P3SrmSnapEnergy
  P3LastRelativeResidual = P3SrmSnapRelRes
  P6ReactionSumX = P3SrmSnapRx
  P6ReactionSumY = P3SrmSnapRy
  CurrentIncrement = P3SrmSnapInc
  CurrentIteration = P3SrmSnapIter
  P3ActivePrefix = P3SrmSnapPrefix
  If NumberOfElement >= 1 Then
    If Not P3ElementActiveReady Then P3InitElementActive
    For k = 0 To NumberOfElement - 1
      If k <= UBound(P3SrmSnapActive) Then P3ElementActive(k) = P3SrmSnapActive(k)
    Next k
  End If
  ReDim P3AppliedForce(lastDof)
  ReDim P3SelfWeightForce(lastDof)
  ReDim P3LockedSelfWeight(lastDof)
  ReDim P3LockedApplied(lastDof)
  ReDim P3BoundaryDisp(lastDof)
  For i = 0 To lastDof
    NodeCond(i) = P3SrmSnapNodeCond(i)
    P3BoundaryDisp(i) = P3SrmSnapBoundaryDisp(i)
    P3AppliedForce(i) = P3SrmSnapApplied(i)
    P3SelfWeightForce(i) = P3SrmSnapSelfWeight(i)
    P3LockedSelfWeight(i) = P3SrmSnapLockedSelf(i)
    P3LockedApplied(i) = P3SrmSnapLockedApplied(i)
  Next i
  P3BumpConstraintGeneration
  P6InvalidateActiveDependentCaches
  For k = 0 To NumberOfElement - 1
    For im = 0 To 3
      For i = 0 To 16
        Elem(k).Stmat(i, im) = P3SrmSnapStmat(i, im, k)
        Elem(k).mStmat(i, im) = P3SrmSnapMStmat(i, im, k)
      Next i
    Next im
    For gp = 0 To 2
      Elem(k).JointContact(gp) = P3SrmSnapJointContact(gp, k)
    Next gp
  Next k
  GWRestoreSrmState mSrmWaterState
  P3RestoreCommittedMaterialState False
  P3InvalidateElasticKmatCache
  P3MarkAllTangentDirty
  P3TrialStateValid = False
  If Not P3RebuildTangentFromSpmat() Then Exit Function
  FEMAppendRunLog "SRM復元", "PASS", "保存したFs=" & Format$(P3SrmSnapFs, "0.000") & " 変位max=" & Format$(P3SrmSnapMaxDisp, "0.000E+00") & " 残差=" & Format$(P3SrmSnapRelRes, "0.000E+00")
  FEMIncrementRestore
  P3RestoreSrmSuccessSnapshot = True
End Function

Public Sub P3PrepareOutputResidual()
  Dim i As Long
  Dim appliedOk As Boolean, lockedOk As Boolean
  If lastDof < 0 Then Exit Sub
  P3UseNonlinearResidual = True
  On Error Resume Next
  lockedOk = (UBound(P3LockedSelfWeight) >= lastDof And UBound(P3LockedApplied) >= lastDof)
  If Err.number <> 0 Then lockedOk = False
  Err.Clear
  On Error GoTo 0
  If lockedOk Then
    ' Accepted loads may differ from potential body/applied vectors after a
    ' RESET or a partial loading history. Diagnostics must use the committed
    ' target, including when the checkpoint was loaded without another solve.
    ReDim OriginalForce(lastDof)
    For i = 0 To lastDof
      OriginalForce(i) = P3LockedSelfWeight(i) + P3LockedApplied(i)
    Next i
    ComputeResidual
    Exit Sub
  End If
  On Error Resume Next
  appliedOk = (UBound(P3AppliedForce) >= lastDof)
  If Err.number <> 0 Then appliedOk = False
  Err.Clear
  If UBound(P3SelfWeightForce) < lastDof Then
    On Error GoTo 0
    Exit Sub
  End If
  If Err.number <> 0 Then
    On Error GoTo 0
    Exit Sub
  End If
  On Error GoTo 0
  ReDim OriginalForce(lastDof)
  For i = 0 To lastDof
    OriginalForce(i) = P3SelfWeightForce(i)
    If appliedOk Then OriginalForce(i) = OriginalForce(i) + P3AppliedForce(i)
  Next i
  ComputeResidual
End Sub

Private Sub P3RegisterStaticResumeCandidate()
  ' Called only after the native checkpoint reader has validated and restored
  ' the accepted state. This is eligibility, never a fabricated PASS status.
  ' Current force equilibrium, boundary displacements and the complete static
  ' prefix are still checked at the eventual Fs=1 reuse point below.
  mAcceptedStaticResume = False
  If FSActive Or P6MixedUP Or P6ConsolActive Or Not P3GravityCommitted Then Exit Sub
  If Not P2IsFinite(P3CurrentStrengthFactor) Then Exit Sub
  If Abs(P3CurrentStrengthFactor - 1#) > 0.000000000001 Then Exit Sub
  Select Case femIoResumeKind
    Case "GRAVITY", "APPLY", "LOAD"
      mAcceptedStaticResume = True
  End Select
End Sub

Private Function P3CanReuseStaticPrefixForFs1() As Boolean
  Dim i As Long, lastActive As Long, hasApply As Boolean, kindText As String
  If P6ReadSetting("SRM_REUSE_STATIC_FS1", 0#) <> 1# Then Exit Function
  If P3SrmTrialRunning Or P3UserCancel Or P3SearchFatal Then Exit Function
  If FSActive Or P6MixedUP Or P6ConsolActive Then Exit Function
  If Not P3GravityCommitted Then Exit Function
  If P3GravityReuseStatus <> "PASS" And Not mAcceptedStaticResume Then Exit Function
  If ResultStatus <> RESULT_NOT_RUN And ResultStatus <> RESULT_PASS Then Exit Function
  If Not P2IsFinite(P3CurrentStrengthFactor) Then Exit Function
  If Abs(P3CurrentStrengthFactor - 1#) > 0.000000000001 Then Exit Function
  If P3SrmReplayStart <> 0 Or P3SrmReplayLimit < 1 Then Exit Function
  ' Do not use the reset/stale residual of a just-loaded run. Rebuild the
  ' target from accepted locked loads and measure the restored internal force.
  If mAcceptedStaticResume Then P3PrepareOutputResidual
  ' The checkpoint restores nodal displacement and its target separately.
  ' Recompute this guard instead of using the reset/stale boundary metrics.
  Call P3UpdateBoundaryDispError(1#)
  If Not P2IsFinite(RelativeResidualFree) Or RelativeResidualFree < 0# Then Exit Function
  If RelativeResidualFree > P3_ENGINEERING_RESIDUAL Or Not P3BoundaryDispSatisfied() Then Exit Function
  For i = 1 To P3SrmReplayLimit
    If P3StageOn(i) Then
      kindText = P3StageKind(i)
      If kindText <> "GRAVITY" And kindText <> "APPLY" And kindText <> "LOAD" Then Exit Function
      If kindText <> "GRAVITY" Then hasApply = True
      lastActive = i
    End If
  Next i
  If Not hasApply Or lastActive < 1 Then Exit Function
  If P3LastCompletedStage <> P3StageId(lastActive) Then Exit Function
  P3CanReuseStaticPrefixForFs1 = True
End Function

Private Function P3ReadSrmScanStep(ByRef scanStep As Double) As Boolean
  Dim raw As String
  On Error GoTo InvalidSetting
  raw = P6ReadTextSetting("SRM_SCAN_STEP", "0.1")
  If Not IsNumeric(raw) Then GoTo InvalidSetting
  scanStep = CDbl(raw)
  If Not P2IsFinite(scanStep) Then GoTo InvalidSetting
  If scanStep < 0.001 Or scanStep > 1# Then GoTo InvalidSetting
  P3ReadSrmScanStep = True
  Exit Function
InvalidSetting:
  If Err.number <> 0 And Err.number <> 6 And Err.number <> 13 Then Err.Raise Err.number, Err.source, Err.description
  Err.Clear
  SetAnalysisFailure RESULT_INPUT_ERROR, "SRM_SCAN_STEPは0.001以上1以下の数値を指定してください。", vbObjectError + 3291, -1, -1, CurrentIncrement, CurrentIteration
End Function

Private Function P3CanReuseGravityForFs1() As Boolean
  Dim i As Long, kindText As String
  P3CanReuseGravityForFs1 = False
  If P3GravityReuseStatus <> "PASS" And P3GravityReuseStatus <> "DEFER" Then Exit Function
  If Abs(P3CurrentStrengthFactor - 1#) > 0.000000000001 Then Exit Function
  If P3SrmReplayLimit < 1 Then Exit Function
  For i = 1 To P3SrmReplayLimit
    If P3StageOn(i) Then
      kindText = P3StageKind(i)
      If kindText <> "GRAVITY" Then Exit Function
    End If
  Next i
  P3CanReuseGravityForFs1 = True
End Function


' BEGIN_VERIFIED_FAILURE_REUSE
Public Sub P3RegisterVerifiedIterationFailure(ByVal fsValue As Double, ByVal relativeRes As Double, ByVal linearRes As Double, ByVal plasticPoints As Long, ByVal loadFactor As Double, ByVal maximumDisp As Double, ByVal correction As Double, ByVal finalStep As Double, ByVal retryCount As Long, ByVal sharedIterations As Long, ByVal sourceIncrement As Long, ByVal proofId As String)
  ' Opt-in host API, disabled in normal workbook runs. The host MUST verify
  ' exact input/settings/mesh, numerical source, convergence constants and DLL
  ' hashes against the completed native trial's immutable evidence first.
  ' Only failed outcomes are reused. No displacement/stress state is loaded.
  Dim key As String
  If Not P2IsFinite(fsValue) Or fsValue <= 1# Then GoTo InvalidEvidence
  If Not P2IsFinite(relativeRes) Or relativeRes <= P3_ENGINEERING_RESIDUAL Then GoTo InvalidEvidence
  If Not P2IsFinite(linearRes) Or linearRes <> 0# Or plasticPoints < 1 Then GoTo InvalidEvidence
  If Not P2IsFinite(loadFactor) Or loadFactor <= 0# Or loadFactor > 1# Then GoTo InvalidEvidence
  If Not P2IsFinite(maximumDisp) Or maximumDisp < 0# Or Not P2IsFinite(correction) Or correction < 0# Then GoTo InvalidEvidence
  If Not P2IsFinite(finalStep) Or finalStep <= 0# Or sharedIterations <> P3_MAX_GLOBAL_ITERATIONS Then GoTo InvalidEvidence
  If retryCount < P3_MAX_STEP_RETRIES And finalStep * 0.5 >= P3_MIN_STEP_FACTOR Then GoTo InvalidEvidence
  If sourceIncrement < 1 Or Len(proofId) = 0 Or Len(proofId) > 128 Then GoTo InvalidEvidence
  If mVerifiedFailurePending Is Nothing Then Set mVerifiedFailurePending = CreateObject("Scripting.Dictionary")
  key = Format$(fsValue, "0.000000000000")
  If mVerifiedFailurePending.Exists(key) Then GoTo InvalidEvidence
  mVerifiedFailurePending.Add key, Array(fsValue, relativeRes, linearRes, plasticPoints, loadFactor, maximumDisp, correction, finalStep, retryCount, sharedIterations, sourceIncrement, proofId)
  Exit Sub
InvalidEvidence:
  Err.Raise vbObjectError + 3298, "P3RegisterVerifiedIterationFailure", "検証済み未収束試行の条件が一致しません。"
End Sub

Private Sub P3BeginVerifiedFailureReuse()
  Dim requested As Object, i As Long
  Set requested = mVerifiedFailurePending: Set mVerifiedFailurePending = Nothing
  Set mVerifiedFailureActive = Nothing: mVerifiedFailureReuseCount = 0
  If requested Is Nothing Then Exit Sub
  ' Cold, dry GRAVITY-only replay resets the next trial's numerical state.
  ' Preserved-state/coupled prefixes and cost-dependent search are excluded.
  If GWActive Or FSActive Or P6MixedUP Or P3HasJointElements Or P3SrmReplayStart > 0 Or P3SrmReplayLimit < 1 Or V3CostSearchEnabled Then GoTo UnsupportedReuse
  If Not P3FlowPolicyIsDavis() Or P6ReadSetting("SRM_FIXED_FS", 0#) <> 0# Then GoTo UnsupportedReuse
  For i = 1 To P3SrmReplayLimit
    If P3StageOn(i) And P3StageKind(i) <> "GRAVITY" Then GoTo UnsupportedReuse
  Next i
  Set mVerifiedFailureActive = requested
  Exit Sub
UnsupportedReuse:
  Err.Raise vbObjectError + 3298, "P3BeginVerifiedFailureReuse", "この解析条件では未収束試行の再利用に対応していません。"
End Sub

Private Function P3TryReuseVerifiedIterationFailure(ByVal fsValue As Double) As Boolean
  Dim key As String, item As Variant, detail As String
  If mVerifiedFailureActive Is Nothing Then Exit Function
  If P3UserCancel Or P3SearchFatal Then Exit Function
  key = Format$(fsValue, "0.000000000000")
  If Not mVerifiedFailureActive.Exists(key) Then Exit Function
  item = mVerifiedFailureActive(key): mVerifiedFailureActive.Remove key
  ' These are explicitly historical failure diagnostics, never a restored
  ' material state. All successful states are recomputed in this workbook.
  detail = "VERIFIED_FAILURE_REUSE;proof=" & CStr(item(11)) & ";source_fs=" & CStr(item(0)) & ";source_increment=" & CStr(item(10)) & ";source_load_factor=" & CStr(item(4))
  SetAnalysisFailure RESULT_NONCONVERGED, detail, vbObjectError + 3203, -1, -1, CLng(item(10)), CLng(item(9))
  P3FailureKind = "GLOBAL_ITERATION_LIMIT"
  P3FailureResidual = CDbl(item(1)): P3FailureLinearResidual = CDbl(item(2)): P3FailurePlasticPoints = CLng(item(3))
  P3FailureLambda = CDbl(item(4)): P3FailureMaxDisp = CDbl(item(5)): P3FailureCorrection = CDbl(item(6))
  RelativeResidualFree = CDbl(item(1))
  P3SrmTrialFailNote = detail
  P6SolverEvent "VERIFIED_SRM_FAILURE_REUSE", detail & ";shared_iterations=" & CStr(item(9)) & ";delta_lambda=" & CStr(item(7)) & ";retry_count=" & CStr(item(8))
  mVerifiedFailureReuseCount = mVerifiedFailureReuseCount + 1
  P3TryReuseVerifiedIterationFailure = True
End Function

Public Function P3VerifiedFailureReuseCount() As Long
  P3VerifiedFailureReuseCount = mVerifiedFailureReuseCount
End Function
' END_VERIFIED_FAILURE_REUSE

' Capture the initial plan before gravity commits water and displacement state.
' Both checkpoint comparison and trial execution must use this same scope.
Private Function P7GravityPlanEligible() As Boolean
  If P3StageN < 2 Then Exit Function
  If Not P3StageOn(1) Or P3StageKind(1) <> "GRAVITY" Then Exit Function
  If Not P3StageOn(2) Or P3StageKind(2) <> "SRM" Then Exit Function
  If Not P3FlowPolicyIsDavis() Or FSActive Or P6MixedUP Or P6ConsolActive Or P3HasJointElements Then Exit Function
  If FSRequested(P3StageId(1)) Or GWNeedsRamp() Or P3HasNonzeroPrescribedDisp() Then Exit Function
  P7GravityPlanEligible = True
End Function

Private Function P7FixedGravityEligible() As Boolean
  If P6ReadSetting("SRM_FIXED_FS", 0#) <= 0# Then Exit Function
  P7FixedGravityEligible = P7GravityPlanEligible()
End Function

Private Sub P7CaptureProgressPlan()
  Dim mode As String
  mP8PassFs = 0#: mP8PassStep = 0#: mP8TrialStep = 0#
  mP8Verify = False: mP8ShortcutAccepted = False
  mP8Inherit = False: mP8Predict = False
  mP7FixedEligible = P7FixedGravityEligible()
  mP7SearchMode = vbNullString
  mP7SearchActive = False: mP7CanDefer = False: mP7CanStop = False
  P7FosStalledFs = 0#
  If P6ReadSetting("SRM_FIXED_FS", 0#) > 0# Then Exit Sub
  If Not P7ProbeSelected() Then Exit Sub
  If Not P7GravityPlanEligible() Then Exit Sub
  ' Only automatic PROBE searches default to STOP. Explicit OFF still opts out.
  mode = UCase$(Trim$(P6ReadTextSetting("SRM_PROGRESS_MODE", "STOP")))
  If mode = "OBSERVE" Or mode = "STOP" Then mP7SearchMode = mode
  If Len(mP7SearchMode) > 0 Then
    mP8Inherit = (P6ReadSetting("P8_INHERIT", 0#) = 1#)
    mP8Predict = (P6ReadSetting("P8_PREDICT", 0#) = 1#)
  End If
End Sub

Public Function P7CheckpointSearch(ByVal stageNo As Long) As String
  Dim scan As Double, h As Double, maximum As Double
  Const fmt As String = "0.00000000000000000E+00"
  If Len(mP7SearchMode) = 0 Then Exit Function
  If stageNo = P3StageId(1) Then Exit Function
  If Not P3ReadSrmScanStep(scan) Then
    P7CheckpointSearch = "INVALID_SCAN_STEP"
    Exit Function
  End If
  maximum = P3ConfiguredMaximumStep()
  h = P3ConfiguredInitialStep(P3_GRAVITY_STEP_SIZE)
  If h > maximum Then h = maximum
  If h < P3_MIN_STEP_FACTOR Then h = P3_MIN_STEP_FACTOR
  P7CheckpointSearch = "search_progress=" & mP7SearchMode & ";scan=" & Format$(scan, fmt) & _
    ";initial=" & Format$(h, fmt) & ";maximum=" & Format$(maximum, fmt) & _
    ";cost=" & IIf(P6ReadSetting("ACCEL_V3_COST_SEARCH", 0#) = 1#, "1", "0")
  If mP7SearchMode = "STOP" Then P7CheckpointSearch = P7CheckpointSearch & ";final=STOP"
  If mP8Inherit Or mP8Predict Then P7CheckpointSearch = P7CheckpointSearch & _
    ";p8_steps=1;inherit=" & IIf(mP8Inherit, "1", "0") & ";predict=" & IIf(mP8Predict, "1", "0")
End Function

Private Function P7ProbeSelected() As Boolean
  P7ProbeSelected = (UCase$(Trim$(P6ReadTextSetting("SRM_CUTBACK_MODE", "OFF"))) = "PROBE")
End Function

Public Function P7CheckpointCutback(ByVal stageNo As Long) As String
  Dim h As Double, maximum As Double, hint As Double, progress As String
  Const fmt As String = "0.00000000000000000E+00"
  If Not mP7FixedEligible Then Exit Function
  If stageNo = P3StageId(1) Then Exit Function
  P7CheckpointCutback = "OFF"
  If Not P7ProbeSelected() Then Exit Function
  h = P3ConfiguredInitialStep(P3_GRAVITY_STEP_SIZE)
  maximum = P3ConfiguredMaximumStep()
  If h > maximum Then h = maximum
  If h < P3_MIN_STEP_FACTOR Then h = P3_MIN_STEP_FACTOR
  hint = P6ReadSetting("SRM_PREV_ACCEPTED_STEP", 0#)
  If P7SeedDepth(h, hint) = 0 Then hint = 0#
  progress = UCase$(Trim$(P6ReadTextSetting("SRM_PROGRESS_MODE", "OFF")))
  If progress <> "OBSERVE" And progress <> "STOP" Then progress = "OFF"
  P7CheckpointCutback = "PROBE;initial=" & Format$(h, fmt) & ";prev=" & Format$(hint, fmt) & ";progress=" & progress
End Function

Private Function P7ReplayFixedTrial(ByRef shortened As Boolean) As Boolean
  shortened = False
  mP7ProbeEnabled = False: mP7ProbeUsed = False: mP7Collect = False
  If mP7FixedEligible And P3SrmReplayStart = 0 And P3SrmReplayLimit = 1 Then
    mP7ProbeEnabled = P7ProbeSelected() And Not FSActive And Not GWNeedsRamp()
  End If
  ' Automatic trials never read the manually supplied fixed-Fs hint.
  mP7SearchActive = (Len(mP7SearchMode) > 0 And P3SrmReplayStart = 0 And P3SrmReplayLimit = 1 And Not FSActive)
  If mP7SearchActive Then
    If GWNeedsRamp() Then mP7SearchActive = False
  End If
  If mP7SearchActive Then P6SolverEvent "P7_SEARCH_ACTIVE", "mode=" & mP7SearchMode & ";fs=" & CStr(P3CurrentStrengthFactor) & ";defer=" & CStr(mP7CanDefer)
  P7CacheReset (mP7ProbeEnabled Or mP7SearchActive)
  P7ReplayFixedTrial = P3ReplayStages(P3SrmReplayLimit)
  P7CacheReset False
  mP7SearchActive = False
  mP7ProbeEnabled = False: mP7Collect = False
  ' Do not run a second gravity history to recheck a shortened trial.
  ' An omitted attempt might have converged. Keep its verdict separate.
  If mP7ProbeUsed And Not P7ReplayFixedTrial And ResultStatus = RESULT_NONCONVERGED Then
    If Not P3IsFatalFailure() Then shortened = True
  End If
End Function

Private Sub P7DescribeProbeFailure()
  If P3SrmTrialClassification <> "PROBE_NONCONVERGED" Then Exit Sub
  If ResultStatus <> RESULT_NONCONVERGED Or AnalysisErrorNumber = 18 Then Exit Sub
  ' Retain the solver's original diagnostic and its error location.
  AnalysisMessage = "短縮経路で未収束。通常経路は未判定です。必要に応じて SRM_CUTBACK_MODE=OFF で再照査してください。" & vbCrLf & AnalysisMessage
End Sub

Private Function P3TryStrengthFactor(ByVal strengthFactor As Double) As Boolean
  Dim coupledSuccess As Boolean, reusedFailure As Boolean, shortened As Boolean
  P3TryStrengthFactor = False
  If V3CostSearchEnabled Then V3BeginTrialCost
  P3ClearTransientFailure
  P3SrmTrialFailNote = vbNullString
  P3SrmTrialClassification = "NONE"
  If FSActive And FSSrmBranch Then FSRestoreSrmParent
  If Not P3SetMaterialForStrengthFactor(strengthFactor) Then
    FEMAppendRunLog "SRM試行", "INVALID_INPUT", "Fs=" & Format$(strengthFactor, "0.000000000000") & ";" & AnalysisMessage
    Exit Function
  End If
  P3SrmTrialCount = P3SrmTrialCount + 1
  P6PerfMark
  FEMProgressFs P3SrmTrialCount, strengthFactor
  If SuppressUserMessages Then SaveP0Progress "srm_try_" & Format$(strengthFactor, "0.000")
  P3SrmTrialRunning = True
  If P3SrmLogStageNo > 0 Then
    P3RunLogStageNo = P3SrmLogStageNo
    P3RunLogKind = P3SrmLogKind
  End If
  FEMAppendRunLog "SRM試行", "TRY", "Fs=" & Format$(strengthFactor, "0.000")
  If Len(mP7SearchMode) = 0 Then reusedFailure = P3TryReuseVerifiedIterationFailure(strengthFactor)
  If Not reusedFailure Then
  If FSActive And FSSrmBranch Then
    coupledSuccess = FSRunSrmTrial()
  Else
    mP8TrialStep = 0#: mP8ShortcutAccepted = False
    coupledSuccess = P7ReplayFixedTrial(shortened)
    If Not coupledSuccess And mP8ShortcutAccepted And Not P3IsFatalFailure() Then
      If P3SrmFailureClass() = "NONCONVERGENCE_BOUNDARY" Then
        ' An accepted shortcut followed by a later failure cannot prove
        ' the normal path fails. Confirm from a clean gravity state once.
        P6SolverEvent "P8_VERIFY", "fs=" & CStr(strengthFactor)
        P3ClearTransientFailure
        mP8Verify = True: mP8TrialStep = 0#: mP8ShortcutAccepted = False
        coupledSuccess = P7ReplayFixedTrial(shortened)
        mP8Verify = False
      End If
    End If
  End If
  End If
  If coupledSuccess Then coupledSuccess = P3SurfaceBoundAllows(strengthFactor)
  If coupledSuccess Then
    P3TryStrengthFactor = True
    P3SrmTrialClassification = "CONVERGED"
    P3SrmLower = strengthFactor
    If mP8Inherit And mP8TrialStep > 0# Then
      mP8PassFs = strengthFactor: mP8PassStep = mP8TrialStep
      P6SolverEvent "P8_PASS_STEP", "fs=" & CStr(strengthFactor) & ";step=" & CStr(mP8PassStep)
    End If
    P3CaptureSrmSuccessSnapshot strengthFactor
    If P3SrmLogStageNo > 0 Then
      P3RunLogStageNo = P3SrmLogStageNo
      P3RunLogKind = P3SrmLogKind
    End If
    FEMAppendRunLog "SRM試行", "PASS", "Fs=" & Format$(strengthFactor, "0.000") & " 残差=" & Format$(RelativeResidualFree, "0.000E+00") & " 変位max=" & Format$(P3SrmSnapMaxDisp, "0.000E+00")
    P6PerfEmit "SRM試行", "PASS"
    If V3CostSearchEnabled Then V3RecordTrialCost True
  Else
    P3SrmTrialClassification = P3SrmFailureClass(shortened)
    P7DescribeProbeFailure
    If P3SrmTrialClassification = "PROBE_NONCONVERGED" Then
      P3SrmTrialFailNote = "短縮経路で未収束。通常経路の収束境界は未判定。最終相対残差=" & Format$(P3FailureResidual, "0.000E+00")
      P6SolverEvent "P7_PROBE_NONCONVERGED", "baseline_replay=0;boundary=UNDETERMINED;cause=" & P3FailureKind
    End If
    If Len(P3SrmTrialFailNote) = 0 Then P3SrmTrialFailNote = AnalysisMessage
    If P3SrmLogStageNo > 0 Then
      P3RunLogStageNo = P3SrmLogStageNo
      P3RunLogKind = P3SrmLogKind
    End If
    FEMAppendRunLog "SRM試行", "FAIL", "Fs=" & Format$(strengthFactor, "0.000") & " class=" & P3SrmTrialClassification & " cause=" & P3FailureKind & " " & P3SrmTrialFailNote
    If reusedFailure Then
      P6PerfEmit "SRM試行", "REUSED_FAILURE"
    Else
      P6PerfEmit "SRM試行", "FAIL"
    End If
    If V3CostSearchEnabled And Not P3IsFatalFailure() And P3SrmTrialClassification <> "LOW_LOAD_PROGRESS" Then V3RecordTrialCost False
  End If
  P3SrmTrialRunning = False
End Function

Private Function P3SurfaceBoundAllows(ByVal factor As Double) As Boolean
  Dim bound As Double, davisBound As Double, knownBound As Boolean
  P3SurfaceBoundAllows = True
  bound = P6ReadSetting("SRM_GLOBAL_FS_UPPER", 0#)
  knownBound = (bound > 0#)
  If Not P3FlowPolicyIsInconsistent() Then
    davisBound = P6ReadSetting("SRM_GLOBAL_DAVIS0_FS_UPPER", -1#)
    If davisBound >= 0# Then bound = davisBound: knownBound = True
  End If
  If Not knownBound Then Exit Function
  If factor <= bound + 0.0000001 Then Exit Function
  P3SurfaceBoundAllows = False
  P6SolverEvent "SRM_SURFACE_BOUND_REJECT", "numerical_pass_fs=" & CStr(factor) & ";global_surface_upper=" & CStr(bound) & ";physical_failure_inferred=False"
  SetAnalysisFailure RESULT_INPUT_ERROR, "収束Fsが指定された全体安定の表層上限を超えます。表層メッシュ・材料則・取込条件を確認してください。Fs=" & CStr(factor) & " 上限=" & CStr(bound), vbObjectError + 3249, -1, -1, CurrentIncrement, CurrentIteration
End Function

Private Function P3IntervalKnownUpper() As Double
  Dim bound As Double, davisBound As Double
  If P6ReadSetting("SRM_ANALYTIC_UPPER_INTERVAL", 0#) <> 1# Then Exit Function
  bound = P6ReadSetting("SRM_GLOBAL_FS_UPPER", 0#)
  If Not P3FlowPolicyIsInconsistent() Then
    davisBound = P6ReadSetting("SRM_GLOBAL_DAVIS0_FS_UPPER", -1#)
    If davisBound >= 0# Then bound = davisBound
  End If
  If P2IsFinite(bound) And bound > 0# Then P3IntervalKnownUpper = bound
End Function

Private Function P3PublishKnownUpperInterval(ByVal passingFs As Double, ByVal tolerance As Double, Optional ByVal numericalUpper As Double = 0#) As Boolean
  Dim bound As Double
  bound = P3IntervalKnownUpper()
  If bound <= 0# Then Exit Function
  ' Keep a closer observed numerical boundary distinct from an analytic bound.
  If numericalUpper > 0# And numericalUpper <= bound Then Exit Function
  If Abs(bound - passingFs) > 0.0000001 Then
    If bound < passingFs Or bound - passingFs > tolerance + 0.000000000001 Then Exit Function
  End If
  P3SrmLower = passingFs: P3SrmUpper = bound: FSS = passingFs
  P3PublishFos passingFs, bound, True, True
  P6SolverEvent "SRM_ANALYTIC_UPPER_INTERVAL", "passing_fs=" & CStr(passingFs) & ";upper=" & CStr(bound) & ";upper_role=ANALYTIC_SURFACE_BOUND;mesh_validation_required=True"
  P3PublishKnownUpperInterval = True
End Function

Private Function P3ClampTrialToKnownUpper(ByVal proposed As Double, ByVal passingFs As Double, ByVal tolerance As Double) As Double
  Dim bound As Double, margin As Double
  P3ClampTrialToKnownUpper = proposed
  bound = P3IntervalKnownUpper()
  If bound <= passingFs Or proposed <= bound Then Exit Function
  margin = 0.5 * tolerance
  If margin > 0.5 * (bound - passingFs) Then margin = 0.5 * (bound - passingFs)
  P3ClampTrialToKnownUpper = bound - margin
End Function

Private Function P3FindDescendingPass(ByRef passingFs As Double, ByRef failingFs As Double, ByVal tolerance As Double) As Boolean
  Dim fsValue As Double
  fsValue = P3ClampTrialToKnownUpper(0.9, 0#, tolerance)
  If fsValue < 0.2 Then fsValue = 0.2
  Do
    If P3TryStrengthFactor(fsValue) Then
      passingFs = fsValue
      P3FindDescendingPass = True
      Exit Function
    End If
    If P3SrmAbortIfFatal() Then Exit Function
    failingFs = fsValue
    If fsValue <= 0.2 + 0.000000001 Then Exit Do
    fsValue = fsValue - 0.1
    If fsValue < 0.2 Then fsValue = 0.2
  Loop
  SetAnalysisFailure RESULT_NONCONVERGED, "SRM: Fs=0.2でも自重／載荷が収束しません。メッシュ・拘束・強度を確認してください。", vbObjectError + 3220, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
  P3SrmNote = "SRM失敗: 下限でも非収束"
End Function

Private Function P3SrmAbortIfFatal() As Boolean
  P3SrmAbortIfFatal = False
  If Not P3IsFatalFailure() And P3SrmTrialClassification <> "NUMERICAL_FAILURE" And _
    P3SrmTrialClassification <> "LOW_LOAD_PROGRESS" And P3SrmTrialClassification <> "PROBE_NONCONVERGED" Then Exit Function
  P3FosInterpretation = "UNDETERMINED"
  P3FosBracket = False: P3FosFail = 0#: P3FosMid = 0#: P3FosWidth = 0#: FSS = 0#
  P3FosPass = P3SrmLower: P3SrmUpper = 0#
  P3SrmNote = "SRM探索停止: 数値障害を破壊上限に使用しません。直前収束Fs=" & Format$(P3SrmLower, "0.000") & "。" & AnalysisMessage
  P6SolverEvent "SRM_NUMERICAL_ABORT", "class=" & P3SrmTrialClassification & ";cause=" & P3FailureKind & ";last_converged_fs=" & Format$(P3SrmLower, "0.000000000000")
  P3SrmAbortIfFatal = True
End Function

Private Function P7TrySearchPoint(ByRef candidate As Double, ByRef lower As Double, ByVal tolerance As Double, ByRef stalledFs As Double) As Boolean
  ' Three outcomes: full pass, ordinary failure/error, or a stalled endpoint.
  ' Never put a stopped candidate into the numerical failure bracket.
  Dim pending As Double, passed As Boolean
  stalledFs = 0#
  If mP7SearchMode <> "STOP" Then
    P7TrySearchPoint = P3TryStrengthFactor(candidate)
    Exit Function
  End If
  Do
    mP7CanStop = (lower > 0# And candidate > lower)
    mP7CanDefer = (mP7CanStop And Not P3SrmWidthReached(lower, candidate, tolerance))
    passed = P3TryStrengthFactor(candidate)
    mP7CanDefer = False: mP7CanStop = False
    If P3IsFatalFailure() Then Exit Function
    If passed Then
      If pending = 0# Then
        P7TrySearchPoint = True
        Exit Function
      End If
      lower = candidate
    Else
      If P3SrmTrialClassification <> "LOW_LOAD_PROGRESS" Or lower <= 0# Or candidate <= lower Then Exit Function
      pending = candidate
    End If
    If P3SrmWidthReached(lower, pending, tolerance) Then
      ' The candidate may already have stopped before the latest midpoint PASS.
      ' In that case reuse the observation, not another replay of the same Fs.
      stalledFs = pending
      Exit Function
    End If
    If Not passed Then P6SolverEvent "P7_SEARCH_DEFER", "fs=" & CStr(pending) & ";lower=" & CStr(lower) & ";boundary=UNDETERMINED"
    candidate = lower + (pending - lower) * 0.5
  Loop
End Function

Public Function P7ProgressStopNote() As String
  P7ProgressStopNote = "収束Fs=" & Format$(P3FosPass, "0.000000") & "、荷重停滞で探索終了 Fs=" & Format$(P7FosStalledFs, "0.000000") & _
    "（停滞点の全荷重収束は未判定）。試行=" & CStr(P3SrmTrialCount) & " 判定=PROGRESS_STOP FOS_FAIL=NA"
End Function

Private Function P3RunStrengthReduction() As Boolean
  Dim fsValue As Double, fMax As Double, fTol As Double
  Dim flow As Double, fHigh As Double, stepValue As Double
  Dim bisectCount As Long, baselineWidth As Double, stalledFs As Double
  Dim scanStep As Double, reuseStaticPrefix As Boolean, reuseLabel As String
  P3RunStrengthReduction = False
  P3SrmTrialCount = 0
  P7FosStalledFs = 0#
  P3SrmLower = 0#
  P3SrmUpper = 0#
  P3SrmSnapReady = False
  V3CostSearchEnabled = (P6ReadSetting("ACCEL_V3_COST_SEARCH", 0#) = 1#)
  P3BeginVerifiedFailureReuse
  V3BracketStep = 0
  V3LastPassCostSec = 0#: V3LastFailCostSec = 0#
  V3PassCostSamples = 0: V3FailCostSamples = 0
  fMax = P3EffectiveSrmFmax()
  fTol = P3EffectiveSrmTolerance()
  If P6ReadSetting("SRM_ANALYTIC_UPPER_INTERVAL", 0#) = 1# And P3IntervalKnownUpper() <= 0# Then
    SetAnalysisFailure RESULT_INPUT_ERROR, "解析上限を併用するには正の既知上限が必要です。", vbObjectError + 3250, -1, -1, 0, 0
    Exit Function
  End If
  fsValue = P6ReadSetting("SRM_FIXED_FS", 0#)
  If fsValue > 0# Then
    If Abs(fsValue - 1#) <= 0.000000000001 And P3CanReuseStaticPrefixForFs1() Then
      If Not P3SurfaceBoundAllows(1#) Then
        P3SrmTrialClassification = "NUMERICAL_FAILURE"
        Call P3SrmAbortIfFatal
        Exit Function
      End If
      P6SrmFs1ReuseCount = P6SrmFs1ReuseCount + 1
      P3SrmTrialCount = P3SrmTrialCount + 1
      P3SrmTrialClassification = "CONVERGED": P3SrmTrialFailNote = vbNullString
      P3CaptureSrmSuccessSnapshot 1#
      P3MaxTrialDisp = P3SrmSnapMaxDisp
      P3SrmLower = 1#: FSS = 1#
      P3PublishFos 1#, 0#, False
      P6SolverEvent "FIXED_FS1_VERIFIED_REUSE", "source=CONVERGED_STATIC_PREFIX;acceptance=UNCHANGED"
      P3RunStrengthReduction = True
      Exit Function
    End If
    FEMAppendRunLog "SRM", "FIXED", "Fs=" & Format$(fsValue, "0.000") & " 探索は行わない"
    If P3TryStrengthFactor(fsValue) Then
      FSS = fsValue
      P3PublishFos fsValue, 0#, False
      P3RunStrengthReduction = True
    Else
      FSS = 0#: P3FosPass = 0#: P3FosFail = 0#: P3FosMid = 0#: P3FosWidth = 0#: P3FosBracket = False
      P3FosInterpretation = "UNDETERMINED"
      P3SrmNote = "固定Fs=" & Format$(fsValue, "0.000") & " の検証に失敗。設計安全率は未確定。class=" & P3SrmTrialClassification & ";cause=" & P3FailureKind
      If P3SrmTrialClassification = "LOW_LOAD_PROGRESS" Then
        P3SrmNote = "固定Fs=" & CStr(fsValue) & " " & P3SrmTrialFailNote
        P6SolverEvent "FIXED_FS_PROGRESS_STOP", P3SrmNote
      ElseIf P3SrmTrialClassification = "PROBE_NONCONVERGED" Then
        P3SrmNote = "固定Fs=" & Format$(fsValue, "0.000") & " " & P3SrmTrialFailNote
        P6SolverEvent "FIXED_FS_PROBE_ONLY", P3SrmNote
      Else
        P6SolverEvent "FIXED_FS_REJECT", P3SrmNote
      End If
    End If
    Exit Function
  End If
  If P3IntervalKnownUpper() > 0# And P3IntervalKnownUpper() < 0.2 Then
    SetAnalysisFailure RESULT_INPUT_ERROR, "SRM: 指定された解析上限が探索下限Fs=0.2未満です。探索範囲と上限を確認してください。", vbObjectError + 3251, -1, -1, 0, 0
    P3FosInterpretation = "UNDETERMINED": FSS = 0#
    Exit Function
  End If
  If Not P3ReadSrmScanStep(scanStep) Then
    FSS = 0#: P3FosInterpretation = "UNDETERMINED"
    Exit Function
  End If
  fsValue = 1#
  reuseStaticPrefix = P3CanReuseStaticPrefixForFs1()
  If P3CanReuseGravityForFs1() Or reuseStaticPrefix Then
    If reuseStaticPrefix Or P3GravityReuseStatus = "PASS" Then
      If Not P3SurfaceBoundAllows(1#) Then
        P3SrmTrialClassification = "NUMERICAL_FAILURE"
        Call P3SrmAbortIfFatal
        Exit Function
      End If
    End If
    If reuseStaticPrefix Then reuseLabel = "STATIC_PREFIX" Else reuseLabel = "GRAVITY"
    P6SrmFs1ReuseCount = P6SrmFs1ReuseCount + 1
    P3SrmTrialCount = P3SrmTrialCount + 1
    P6PerfMark
    FEMProgressFs P3SrmTrialCount, 1#
    If P3SrmLogStageNo > 0 Then
      P3RunLogStageNo = P3SrmLogStageNo
      P3RunLogKind = P3SrmLogKind
    End If
    FEMAppendRunLog "SRM試行", "TRY", "Fs=1.000 REUSE_FROM_" & reuseLabel
    If reuseStaticPrefix Or P3GravityReuseStatus = "PASS" Then
      P3CaptureSrmSuccessSnapshot 1#
      P3MaxTrialDisp = P3SrmSnapMaxDisp
      FEMAppendRunLog "SRM試行", "PASS", "Fs=1.000 PASS_REUSED_FROM_" & reuseLabel & " 残差=" & Format$(RelativeResidualFree, "0.000E+00")
      P6PerfEmitReuse "PASS_REUSED"
      flow = 1#
      P3SrmLower = 1#
      If P3PublishKnownUpperInterval(flow, fTol) Then P3RunStrengthReduction = True: Exit Function
      stepValue = scanStep
      Do
        fsValue = flow + stepValue
        If fsValue > fMax Then fsValue = fMax
        fsValue = P3ClampTrialToKnownUpper(fsValue, flow, fTol)
        If P7TrySearchPoint(fsValue, flow, fTol, stalledFs) Then
          flow = fsValue
          If P3PublishKnownUpperInterval(flow, fTol) Then P3RunStrengthReduction = True: Exit Function
          If Abs(flow - fMax) <= 0.000000001 Then
            P3SrmLower = flow
            P3SrmUpper = fMax
            FSS = flow
            P3PublishFos flow, fMax, False
            P3RunStrengthReduction = True
            Exit Function
          End If
        Else
          If stalledFs > 0# Then GoTo RestoreLower
          If P3SrmAbortIfFatal() Then Exit Function
          fHigh = fsValue
          Exit Do
        End If
      Loop
    Else
      P3SrmTrialClassification = P3SrmFailureClass()
      If P3SrmAbortIfFatal() Then Exit Function
      FEMAppendRunLog "SRM試行", "FAIL", "Fs=1.000 FAIL_REUSED_FROM_GRAVITY class=" & P3SrmTrialClassification
      P6PerfEmitReuse "FAIL_REUSED"
      fHigh = 1#
      If Not P3FindDescendingPass(flow, fHigh, fTol) Then Exit Function
    End If
  ElseIf P3TryStrengthFactor(fsValue) Then
    flow = fsValue
    If P3PublishKnownUpperInterval(flow, fTol) Then P3RunStrengthReduction = True: Exit Function
    stepValue = scanStep
    Do
      fsValue = flow + stepValue
      If fsValue > fMax Then fsValue = fMax
      fsValue = P3ClampTrialToKnownUpper(fsValue, flow, fTol)
      If P7TrySearchPoint(fsValue, flow, fTol, stalledFs) Then
        flow = fsValue
        If P3PublishKnownUpperInterval(flow, fTol) Then P3RunStrengthReduction = True: Exit Function
        If Abs(flow - fMax) <= 0.000000001 Then
          P3SrmLower = flow
          P3SrmUpper = fMax
          FSS = flow
          P3PublishFos flow, fMax, False
          P3SrmNote = P3SrmNote & " FMAXまで収束"
          P3RunStrengthReduction = True
          Exit Function
        End If
      Else
        If stalledFs > 0# Then GoTo RestoreLower
        If P3SrmAbortIfFatal() Then Exit Function
        fHigh = fsValue
        Exit Do
      End If
    Loop
  Else
    If P3SrmAbortIfFatal() Then Exit Function
    fHigh = 1#
    If Not P3FindDescendingPass(flow, fHigh, fTol) Then Exit Function
  End If
  P3SrmUpper = fHigh
  If P3PublishKnownUpperInterval(flow, fTol, fHigh) Then P3RunStrengthReduction = True: Exit Function
  If V3CostSearchEnabled Then
    baselineWidth = fHigh - flow
    Do While Not P3SrmWidthReached(0#, baselineWidth, fTol): baselineWidth = baselineWidth * 0.5: Loop
    fTol = baselineWidth
  End If
  AccelSrmWidthTarget = fTol
  bisectCount = 0
  Do While Not P3SrmWidthReached(flow, fHigh, fTol) And bisectCount < 40
    fsValue = P3ClampTrialToKnownUpper(NextFsByBracket(flow, fHigh, fTol), flow, fTol)
    If P3SrmWidthReached(flow, fHigh, fTol) Then Exit Do
    If P7TrySearchPoint(fsValue, flow, fTol, stalledFs) Then
      flow = fsValue
      If P3PublishKnownUpperInterval(flow, fTol, fHigh) Then P3RunStrengthReduction = True: Exit Function
    Else
      If stalledFs > 0# Then GoTo RestoreLower
      If P3SrmAbortIfFatal() Then Exit Function
      fHigh = fsValue
    End If
    bisectCount = bisectCount + 1
  Loop
RestoreLower:
  If P3SrmSnapReady And Abs(P3SrmSnapFs - flow) <= 0.000000001 Then
    If Not P3RestoreSrmSuccessSnapshot() Then
      SetAnalysisFailure RESULT_NONCONVERGED, "SRM: 収束Fs=" & Format$(flow, "0.000") & " の保存状態を復元できませんでした。", vbObjectError + 3221, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
      P3FailureKind = "STATE_RESTORE": P3SrmTrialClassification = "NUMERICAL_FAILURE"
      Call P3SrmAbortIfFatal
      Exit Function
    End If
  ElseIf Not P3TryStrengthFactor(flow) Then
    If ResultStatus = RESULT_PASS Or Len(ResultStatus) = 0 Then
      SetAnalysisFailure RESULT_NONCONVERGED, "SRM: 最後に収束したFs=" & Format$(flow, "0.000") & " の再解析に失敗しました。", vbObjectError + 3221, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
    End If
    P3FailureKind = "FINAL_VERIFICATION": P3SrmTrialClassification = "NUMERICAL_FAILURE"
    Call P3SrmAbortIfFatal
    Exit Function
  End If
  FSS = flow
  P3SrmLower = flow
  If stalledFs > 0# Then
    P3SrmUpper = 0#
    P3PublishFos flow, 0#, False
    P7FosStalledFs = stalledFs
    P3FosInterpretation = "PROGRESS_STOP"
    P3SrmNote = P7ProgressStopNote()
    P6SolverEvent "P7_SEARCH_STOP", "fs=" & CStr(stalledFs) & ";lower=" & CStr(flow) & ";tol=" & CStr(fTol) & _
      ";source=" & IIf(stalledFs = fsValue, "DIRECT", "DEFERRED") & ";boundary=UNDETERMINED"
  Else
    P3SrmUpper = fHigh
    P3PublishFos flow, fHigh, True
  End If
  P3ClearTransientFailure
  P3RunStrengthReduction = True
End Function

Private Function P3ReplayStages(ByVal lastIndex As Long) As Boolean
  Dim i As Long, lastI As Long, startI As Long, ranAny As Boolean
  Dim previousQuiet As Boolean
  P3ReplayStages = False
  lastI = lastIndex
  If lastI > P3StageN Then lastI = P3StageN
  If lastI < 0 Then lastI = 0
  startI = P3SrmReplayStart
  If startI < 0 Then startI = 0
  previousQuiet = P3ReplayQuiet
  P3ReplayQuiet = True
  If startI <= 0 Then
    P3InitializeTrialState
    If lastI <= 0 Then
      P3FlagsFromPrefix 0
      P3ReplayStages = P3RunLoadStages()
      P3ReplayQuiet = previousQuiet
      Exit Function
    End If
    For i = 1 To lastI
      If P3StageOn(i) Then
        If P3StageKind(i) <> "SRM" Then
          If Not P3ExecuteStage(i) Then
            P3ReplayQuiet = previousQuiet
            Exit Function
          End If
        End If
      End If
    Next i
  Else
    If Not P3OriginSnapReady Then
      SetAnalysisFailure RESULT_INPUT_ERROR, "SRM replay originがありません。RESET/MATSET後のチェックポイントに origin.csv が必要です。", vbObjectError + 3101, -1, -1, 0, 0
      P3ReplayQuiet = previousQuiet
      Exit Function
    End If
    P3ZeroTrialKinematics
    P3RestoreReplayOrigin
    ranAny = False
    For i = startI + 1 To lastI
      If P3StageOn(i) Then
        If P3StageKind(i) <> "SRM" And P3StageKind(i) <> "RESET_U" And P3StageKind(i) <> "RESET_STRESS" And P3StageKind(i) <> "MATSET" Then
          ranAny = True
          If Not P3ExecuteStage(i) Then
            P3ReplayQuiet = previousQuiet
            Exit Function
          End If
        End If
      End If
    Next i
    If Not ranAny Then
      P3FlagsFromPrefix lastI
      If Not P3RunLoadStages() Then
        P3ReplayQuiet = previousQuiet
        Exit Function
      End If
    End If
  End If
  P3ReplayQuiet = previousQuiet
  P3ReplayStages = True
End Function

Private Function P3ExecuteStage(ByVal stageIndex As Long) As Boolean
  Dim kindText As String, materialId As Long, logNo As Long, requiredFs As Double
  Dim stageError As Long, stageDescription As String, stageSource As String
  On Error GoTo StageFailed
  P3ExecuteStage = False
  p3StageResultLogged = False
  If stageIndex < 1 Or stageIndex > P3StageN Then Exit Function
  If Not P3StageOn(stageIndex) Then
    P3ExecuteStage = True
    Exit Function
  End If
  P3ActivePrefix = stageIndex
  kindText = P3StageKind(stageIndex)
  If kindText <> "SRM" Then FEMIncrementClear
  FEMLastProc = "stage " & CStr(stageIndex) & " " & kindText
  materialId = P3StageMaterialId(stageIndex)
  logNo = P3StageId(stageIndex)
  P3RunLogStageNo = logNo
  P3RunLogKind = kindText
  If kindText = "SRM" Then
    P3SrmLogStageNo = logNo
    P3SrmLogKind = "SRM"
  End If
  If Not P3ReplayQuiet Then FEMProgressStage logNo, kindText
  If Not P3ReplayQuiet Then FEMAppendRunLog "ステージ開始", "RUN", kindText
  If kindText = "REFERENCE_U" Then
    FEMReferenceValidateTime logNo
    FEMReferenceCapture logNo
    P3LogStageResult logNo, kindText, "", True, 1#, "応力・塑性履歴を保持した計測変位基準"
    P3WriteStageSnapshot
    P3ExecuteStage = True: Exit Function
  End If
  FSValidateStageEntry logNo, kindText
  If Len(FSLoadingSet(logNo)) > 0 And Not FSRequested(logNo) Then FSCoupledInputError "載荷セットは時間連成のLOAD/APPLY/UNLOADへ指定してください。"
  If kindText <> "SRM" And FSRequested(logNo) Then
    If Not P3GravityCommitted Then FSCoupledInputError "初回の時間連成前に初期水圧を伴う片方向GRAVITYで初期平衡を求めてください。"
    If Not FSActive Then FSPrepare
    FSBeginStageGuard
    If FSResumingStage(logNo) Then
      ' Construction and loading selectors already belong to the accepted state.
    ElseIf kindText = "APPLY" Or kindText = "LOAD" Or kindText = "UNLOAD" Then
      P3OverlayLoadingSheet FSLoadingSet(logNo)
      P3HoldOrphanDofs
    ElseIf kindText = "BIRTH" Or kindText = "DEATH" Then
      If materialId <= 0 Then FSCoupledInputError "施工対象の材料番号が必要です。"
      P3SetMaterialElementsActive materialId, (kindText = "BIRTH")
      P3ActiveSetGen = P3ActiveSetGen + 1
      P6InvalidateActiveDependentCaches
      GWTransientTopology
      FSPrepare
      If kindText = "BIRTH" Then FSInitializeBirth materialId
      P3HoldOrphanDofs
      P3AssembleSelfWeightOnly
      P3RefreshActiveStiffness
    ElseIf kindText = "WATER" Then
      P3AssembleSelfWeightOnly
    ElseIf kindText <> "WAIT" And kindText <> "GRAVITY" Then
      FSCoupledInputError "時間連成の操作はGRAVITY/LOAD/UNLOAD/BIRTH/DEATH/WATER/WAITです。"
    End If
    If Not FSRunStage(logNo, kindText) Then
      FSEndStageGuard False
      Exit Function
    End If
    FSEndStageGuard True
    P3CommitLoadLock True, True
    P3LogStageResult logNo, kindText, P3StageGroup(stageIndex), True, 1#, "FIXED_STRESS t[s]=" & CStr(FSTime)
    P3WriteStageSnapshot
    P3ExecuteStage = True
    Exit Function
  End If
  If FSActive And kindText <> "SRM" Then FSCoupledInputError "時間連成開始後は片方向への切替を行えません。過剰水圧を保持するためFIXED_STRESS/継承を選んでください。"
  If kindText = "WATER" Then
    GWStage GWResolveStageProfile(logNo, P3StageGroup(stageIndex))
    P3AssembleSelfWeightOnly
    P3PlanHasGravity = True: P3PlanHasApply = False
    If Not P3RunLoadStages() Then Exit Function
    P3LogStageResult logNo, kindText, GWResolveStageProfile(logNo, P3StageGroup(stageIndex)), True, 1#, "水圧場固定・再平衡"
    P3WriteStageSnapshot
  ElseIf kindText = "K0_INIT" Then
    If GWEnabled() Then GWStage GWResolveStageProfile(logNo, P3StageGroup(stageIndex))
    If Not P3InitializeK0(P3StageParam(stageIndex)) Then Exit Function
    P3LogStageResult logNo, kindText, "", True, 1#, "明示K0による水平成層の初期平衡（有効応力・全重量・水圧を区別）"
    P3WriteStageSnapshot
  ElseIf kindText = "GRAVITY" Then
    P3PlanHasGravity = True
    P3PlanHasApply = False
    If Not P3ReplayQuiet Then P6PerfMark
    If Not P3RunLoadStages() Then
      If P3CanDeferGravityToSrm(stageIndex) Then
        If Not P3ReplayQuiet Then
          P3LogStageResult logNo, kindText, P3StageGroup(stageIndex), False, 1#, "Fs=1で自重が非収束。後続SRMでFs<1を探索。 " & AnalysisMessage
          FEMAppendRunLog "ステージ", "DEFER", "GRAVITY失敗→SRMへ " & AnalysisMessage
          P6PerfEmit "GRAVITY", "DEFER"
          P3GravityReuseStatus = "DEFER"
        End If
        ' Fs=1 failure is reused by SRM. Preserve its status and reason until
        ' P3TryStrengthFactor resets them for the next independent Fs trial.
        P3ExecuteStage = True
        Exit Function
      End If
      If Not P3ReplayQuiet Then P6PerfEmit "GRAVITY", "FAIL"
      Exit Function
    End If
    If Not P3ReplayQuiet Then
      P3LogStageResult logNo, kindText, P3StageGroup(stageIndex), True, 1#, "自重"
      P3WriteStageSnapshot
      P6PerfEmit "GRAVITY", "PASS"
      P3GravityReuseStatus = "PASS"
    End If
  ElseIf kindText = "APPLY" Or kindText = "LOAD" Then
    P3OverlayLoadingSheet
    P3HoldOrphanDofs
    P3PlanHasGravity = False
    P3PlanHasApply = True
    If Not P3RunLoadStages() Then Exit Function
    P3LogStageResult logNo, kindText, P3StageGroup(stageIndex), True, 1#, "載荷"
    P3WriteStageSnapshot
  ElseIf kindText = "UNLOAD" Then
    P3OverlayLoadingSheet
    P3HoldOrphanDofs
    P3PlanHasGravity = False
    P3PlanHasApply = True
    If Not P3RunLoadStages() Then Exit Function
    P3LogStageResult logNo, kindText, P3StageGroup(stageIndex), True, 1#, "除荷"
    P3WriteStageSnapshot
  ElseIf kindText = "BIRTH" Then
    If materialId <= 0 Then
      SetAnalysisFailure RESULT_INPUT_ERROR, "BIRTHの材料番号がありません。ステージ=" & CStr(logNo), vbObjectError + 3230, -1, -1, CurrentIncrement, CurrentIteration
      Exit Function
    End If
    P3SetMaterialElementsActive materialId, True
    If GWEnabled() Then GWRebuild
    P3HoldOrphanDofs
    P3AssembleSelfWeightOnly
    P3RefreshActiveStiffness
    P3PlanHasGravity = True
    P3PlanHasApply = False
    If Not P3RunLoadStages() Then Exit Function
    P3LogStageResult logNo, kindText, P3StageGroup(stageIndex), True, 1#, "BIRTH 材料=" & CStr(materialId)
    P3WriteStageSnapshot
  ElseIf kindText = "DEATH" Then
    If materialId <= 0 Then
      SetAnalysisFailure RESULT_INPUT_ERROR, "DEATHの材料番号がありません。ステージ=" & CStr(logNo), vbObjectError + 3231, -1, -1, CurrentIncrement, CurrentIteration
      Exit Function
    End If
    P3SetMaterialElementsActive materialId, False
    If GWEnabled() Then GWRebuild
    P3HoldOrphanDofs
    P3AssembleSelfWeightOnly
    P3RefreshActiveStiffness
    P3PlanHasGravity = True
    P3PlanHasApply = False
    If Not P3RunLoadStages() Then Exit Function
    P3LogStageResult logNo, kindText, P3StageGroup(stageIndex), True, 1#, "DEATH 材料=" & CStr(materialId)
    P3WriteStageSnapshot
  ElseIf kindText = "RESET_U" Then
    P3ResetKinematicState False
    P3SrmReplayStart = stageIndex
    P3CaptureReplayOrigin
    If Not P3ReplayQuiet Then
      P3LogStageResult logNo, kindText, P3StageGroup(stageIndex), True, 1#, "変位・応力をゼロ。座標はそのまま"
      P3WriteStageSnapshot
    End If
  ElseIf kindText = "RESET_STRESS" Then
    P3ResetKinematicState True
    P3SrmReplayStart = stageIndex
    P3CaptureReplayOrigin
    If Not P3ReplayQuiet Then
      P3LogStageResult logNo, kindText, P3StageGroup(stageIndex), True, 1#, "座標を変形後にし応力をゼロ"
      P3WriteStageSnapshot
    End If
  ElseIf kindText = "MATSET" Then
    If Not P3ApplyMatSet(stageIndex) Then Exit Function
    P3SrmReplayStart = stageIndex
    P3CaptureReplayOrigin
    If Not P3ReplayQuiet Then
      If Len(P3StateNote) > 0 Then
        P3LogStageResult logNo, kindText, P3StageGroup(stageIndex), True, 1#, "材料を書き換え Fs基準を更新 / " & P3StateNote
      Else
        P3LogStageResult logNo, kindText, P3StageGroup(stageIndex), True, 1#, "材料を書き換え Fs基準を更新"
      End If
      P3WriteStageSnapshot
    End If
  ElseIf kindText = "SRM" Then
    If P6BandBenchOnly Then
      P6FlushBandBench
      FEMAppendRunLog "BAND_LU_BENCH", "ONLY", "重力後にベンチ済み。SRMは実行しない"
      P3LogStageResult logNo, "SRM", P3StageGroup(stageIndex), True, 1#, "BAND_LU_BENCH=1 のためSRM未実行", False
      P3ExecuteStage = True
      Exit Function
    End If
    P3SrmReplayStart = P3LastOriginIndex(stageIndex - 1)
    If FSActive Then FSCaptureSrmParent
    P3FlagsFromPrefix stageIndex - 1
    P3SrmReplayLimit = stageIndex - 1
    If P3SrmReplayLimit < 0 Then P3SrmReplayLimit = 0
    P3ActivePrefix = P3SrmReplayLimit
    If Not P3RunStrengthReduction() Then
      If FSActive Then
        P3SetMaterialForStrengthFactor 1#
        FSRestoreSrmParent
        FSSrmBranch = False
      End If
      Exit Function
    End If
    P3FosSourceStageId = logNo
    If FSActive Then
      FSRecordState logNo, 0#, True
      requiredFs = 1#
      If IsNumeric(P3StageParam(stageIndex)) Then requiredFs = CDbl(P3StageParam(stageIndex))
      If requiredFs <= 0# Then requiredFs = 1#
      If Not P3SetMaterialForStrengthFactor(1#) Then Exit Function
      FSRestoreSrmParent
      FSSrmBranch = False
      If P3HasStageAfter(stageIndex) And FSS + 0.000000001 < requiredFs Then
        SetAnalysisFailure RESULT_NONCONVERGED, "途中SRMの必要Fsに達しないため次工程へ進めません。施工本線の状態は保持しています。", vbObjectError + 3222, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
        P3LogStageResult logNo, "SRM", P3StageGroup(stageIndex), False, FSS, "ゲート未達・親状態保持", True
        Exit Function
      End If
      P3LogStageResult logNo, "SRM", P3StageGroup(stageIndex), True, P3FosDisplayFs(), "親水圧保持の照査枝を時刻別結果へ保存・施工本線へ復帰", True
      FSFrameCaption = "施工本線（SRM照査前の状態） / 工程=" & CStr(logNo) & " / t=" & CStr(FSTime) & " s"
      FSStoreCaption
      P3WriteStageSnapshot
      P3ExecuteStage = True
      Exit Function
    End If
    If P3HasStageAfter(stageIndex) Then
      requiredFs = 1#
      If IsNumeric(P3StageParam(stageIndex)) Then requiredFs = CDbl(P3StageParam(stageIndex))
      If requiredFs <= 0# Then requiredFs = 1#
      If FSS + 0.000000001 < requiredFs Then
        SetAnalysisFailure RESULT_NONCONVERGED, "途中SRM: Fs=" & Format$(FSS, "0.000") & " < 必要 " & Format$(requiredFs, "0.000") & " のため次ステージへ進めません。", vbObjectError + 3222, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
        P3SrmNote = "ゲート未達で中断 Fs=" & Format$(FSS, "0.000")
        P3LogStageResult logNo, "SRM", P3StageGroup(stageIndex), False, FSS, P3SrmNote, True
        Exit Function
      End If
      P3LogStageResult logNo, "SRM", P3StageGroup(stageIndex), True, P3FosDisplayFs(), P3SrmNote, False
      P3WriteStageSnapshot
      FEMProgressPhase "ステージ " & CStr(logNo) & "  SRM通過", "FOS = " & Format$(P3FosDisplayFs(), "0.000") & "  強度を戻して履歴を再生中"
      If Not P3SetMaterialForStrengthFactor(1#) Then
        P3LogStageResult logNo, "SRM", P3StageGroup(stageIndex), False, FSS, "ゲート通過後のFs=1復帰に失敗", True
        Exit Function
      End If
      If FSActive Then
        FSRestoreSrmParent
        FSSrmBranch = False
      ElseIf Not P3ReplayStages(stageIndex - 1) Then
        P3LogStageResult logNo, "SRM", P3StageGroup(stageIndex), False, FSS, "ゲート通過後の履歴再生に失敗", True
        Exit Function
      End If
      P3LogStageResult logNo, "SRM", "", True, FSS, "ゲート通過。強度を戻し履歴を再生して続行", True
    Else
      P3LogStageResult logNo, "SRM", P3StageGroup(stageIndex), True, P3FosDisplayFs(), P3SrmNote, True
      P3WriteStageSnapshot
    End If
  Else
    SetAnalysisFailure RESULT_INPUT_ERROR, "未対応のステージ種別です。ステージ=" & CStr(logNo) & " 種別=" & kindText, vbObjectError + 3233, -1, -1, CurrentIncrement, CurrentIteration
    P3LogStageResult logNo, kindText, P3StageGroup(stageIndex), False, 1#, "未対応種別"
    Exit Function
  End If
  P3ExecuteStage = True
  Exit Function
StageFailed:
  stageError = Err.number: stageDescription = Err.description: stageSource = Err.source
  On Error Resume Next
  FSEndStageGuard False
  On Error GoTo 0
  If ResultStatus = RESULT_INPUT_ERROR Or ResultStatus = RESULT_MATERIAL_ERROR Then Exit Function
  Err.Raise stageError, stageSource, stageDescription
End Function

' Replay bookkeeping for stages already covered by the checkpoint. RESET/SRM are not re-executed; origin comes from origin.csv.
Private Sub P3ApplySkippedStage(ByVal stageIndex As Long)
  Dim kindText As String, materialId As Long
  If stageIndex < 1 Or stageIndex > P3StageN Then Exit Sub
  If Not P3StageOn(stageIndex) Then Exit Sub
  kindText = P3StageKind(stageIndex)
  materialId = P3StageMaterialId(stageIndex)
  P3ActivePrefix = stageIndex
  Select Case kindText
    Case "GRAVITY", "K0_INIT"
      P3PlanHasGravity = True
    Case "APPLY", "LOAD", "UNLOAD"
      ' The checkpoint owns accepted loads/supports. Replaying a named
      ' overlay here uses an uninitialized or unrelated committed state.
      P3PlanHasApply = True
    Case "BIRTH"
      ' Checkpoint already has the born material's Gauss history; only restore the active flag.
      If materialId > 0 Then P3SetMaterialElementsActive materialId, True, False
      P3HoldOrphanDofs
    Case "DEATH"
      If materialId > 0 Then P3SetMaterialElementsActive materialId, False
      P3HoldOrphanDofs
    Case "MATSET"
      If Not P3ApplyMatSet(stageIndex) Then Exit Sub
    Case "RESET_U", "RESET_STRESS", "SRM"
      ' チェックポイントがリセット／SRM後の変位・Gaussを持っているので再実行しない
  End Select
End Sub

Private Function P3RunAnalysis() As Boolean
  Dim strengthFactor As Double, srmIndex As Long, requiredFs As Double
  Dim stageIndex As Long, kindText As String, materialId As Long
  Dim okFlag As Boolean, resumeIndex As Long
  On Error GoTo P3RunFailed
  FEMLastProc = "P3RunAnalysis"
  FSReset
  FSResultsReset
  FEMIncrementReset
  AccelResetRun
  P3RunAnalysis = False
  P1Formulation = P1_FORMULATION_PLANE_STRAIN
  P3SrmTrialCount = 0
  P3SrmLower = 0#
  P3SrmUpper = 0#
  P3SrmNote = "SRMなし"
  P3GravityReuseStatus = "NONE"
  mAcceptedStaticResume = False
  P6SrmFs1ReuseCount = 0
  P3SrmSnapReady = False
  P3ReplayQuiet = False
  P3SrmTrialRunning = False
  P3LastCompletedStage = 0
  P3SupportCondReady = False
  P3ElementActiveReady = False
  P3ActivePrefix = 0
  P3SrmReplayStart = 0
  P3OriginSnapReady = False
  FEMEnsureStageSheets
  P3ResetStageResultSheet
  P3LoadStagePlan
  If ResultStatus = RESULT_INPUT_ERROR Then Exit Function
  If Not FEMDeformationValidatePlan() Then Exit Function
  If Not FEMJointHistoryValidate() Then Exit Function
  If Not FEMGroundValidatePlan() Then Exit Function
  If FEMGroundActive Then FEMDeformationMaterialReport
  P3CaptureOriginalMaterial
  strengthFactor = 1#
  FSS = 1#
  If Not P3SetMaterialForStrengthFactor(strengthFactor) Then Exit Function
  P3InitializeTrialState
  FSPrime
  P7CaptureProgressPlan
  If P3StageN <= 0 Then
    P3FlagsFromPrefix 0
    If P3RunLoadStages() Then
      FSS = strengthFactor
      P3LogStageResult 0, P3StagePlanText, "", True, strengthFactor, "通常解析"
      P3RunAnalysis = True
    End If
    Exit Function
  End If
  femIoResumeStage = FEMIoTryResume()
  If ResultStatus = RESULT_INPUT_ERROR Then Exit Function
  resumeIndex = 0
  If femIoResumeStage > 0 Then
    resumeIndex = femIoResumeIndex
    If resumeIndex > 0 Then P3FlagsFromPrefix resumeIndex
  End If
  For stageIndex = 1 To P3StageN
    If resumeIndex > 0 And stageIndex <= resumeIndex Then
      P3ApplySkippedStage stageIndex
      If ResultStatus = RESULT_INPUT_ERROR Or ResultStatus = RESULT_MATERIAL_ERROR Then Exit Function
      P3LogStageResult P3StageId(stageIndex), P3StageKind(stageIndex), P3StageGroup(stageIndex), True, 1#, "再開スキップ（外部出力）", False
      GoTo P3NextPlanStage
    End If
    If resumeIndex > 0 And stageIndex = resumeIndex + 1 Then
      If Not FEMIoFinishResume() Then Exit Function
      P3RegisterStaticResumeCandidate
      If FSResumingStage(P3StageId(resumeIndex)) Then
        If Not P3ExecuteStage(resumeIndex) Then Exit Function
      End If
    End If
    If Not P3ExecuteStage(stageIndex) Then
      If Not p3StageResultLogged Then P3LogStageResult P3StageId(stageIndex), P3StageKind(stageIndex), P3StageGroup(stageIndex), False, P3CurrentStrengthFactor, AnalysisMessage
      Exit Function
    End If
P3NextPlanStage:
  Next stageIndex
  If resumeIndex > 0 And resumeIndex >= P3StageN Then
    If Not FEMIoFinishResume() Then Exit Function
    P3RegisterStaticResumeCandidate
    If FSResumingStage(P3StageId(resumeIndex)) Then
      If Not P3ExecuteStage(resumeIndex) Then Exit Function
    End If
  End If
  P3RunAnalysis = True
  Exit Function
P3RunFailed:
  FEMLastProc = FEMLastProc & " err=" & CStr(Err.number)
  If Err.number = 9 Then
    SetAnalysisFailure RESULT_RUNTIME_ERROR, "インデックスが有効範囲にありません。場所=" & FEMLastProc & " 要素=" & CStr(FailureElement) & " Ver=" & FEM_BUILD_STAMP, Err.number, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
  Else
    SetAnalysisFailure RESULT_RUNTIME_ERROR, Err.description & " 場所=" & FEMLastProc & " Ver=" & FEM_BUILD_STAMP, Err.number, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
  End If
  P3RunAnalysis = False
End Function

' Load a selected accepted frame for display; never execute a construction step.
Public Sub P3LoadTimeFrame(ByVal folder As String)
  Dim Stage As Long, i As Long
  FSReset
  ResetAnalysisState
  FEMInvalidateInputCache
  FEMInvalidateSettingCache
  SetNodeData
  SetMaterialData
  SetElementData
  P3ElementActiveReady = False
  If Not SetElmMat() Then FSCoupledInputError AnalysisMessage
  SetTotalMat
  P3LoadStagePlan
  If Not FEMDeformationValidatePlan() Then FSCoupledInputError AnalysisMessage
  If Not FEMJointHistoryValidate() Then FSCoupledInputError AnalysisMessage
  If Not FEMGroundValidatePlan() Then FSCoupledInputError AnalysisMessage
  P3CaptureOriginalMaterial
  If Not P3SetMaterialForStrengthFactor(1#) Then FSCoupledInputError AnalysisMessage
  P3InitializeTrialState
  FSPrime
  P7CaptureProgressPlan
  Stage = FEMIoTryResume(folder, True)
  If Stage <= 0 Or ResultStatus = RESULT_INPUT_ERROR Then FSCoupledInputError "時刻別結果を読み込めません。" & AnalysisMessage
  For i = 1 To femIoResumeIndex
    P3ApplySkippedStage i
    If ResultStatus = RESULT_INPUT_ERROR Or ResultStatus = RESULT_MATERIAL_ERROR Then FSCoupledInputError AnalysisMessage
  Next i
  If Not FEMIoFinishResume() Then FSCoupledInputError AnalysisMessage
  P3LastCompletedStage = Stage: P3RunLogStageNo = Stage: P3RunLogKind = femIoResumeKind
  FSSrmBranch = (Dir$(folder & Application.PathSeparator & "branch_only.txt") <> "")
  AnalysisOK = True: ResultStatus = RESULT_PASS
  ResultRevision = ModelRevision
  P3PrepareOutputResidual
  BuildP1Results
  With ThisWorkbook.Worksheets("結果節点")
    .range("A2").Resize(.UsedRange.rows.count, .UsedRange.columns.count).ClearContents
  End With
  With ThisWorkbook.Worksheets("結果要素")
    .range("A2").Resize(.UsedRange.rows.count, .UsedRange.columns.count).ClearContents
  End With
  ThisWorkbook.Worksheets("結果増分").cells.ClearContents
  ThisWorkbook.Worksheets("結果塑性").cells.ClearContents
  SaveStress
  FEMReferenceClearOutput
  SaveDisp
  FEMIncrementSave
  GWWriteResults Stage
  AnalysisMessage = "受理済みの時刻別保存状態を読込: " & folder
  SaveAnalysisReport
  FSStoreViewContext femIoResumeIndex, Stage
End Sub

Function PlaCalc() As Boolean
  PlaCalc = P3RunAnalysis()
  If Not PlaCalc And P3HasLaterEnabledSrm(0) Then
    ' A failure before SRM (or in a later stage) invalidates the final run FOS.
    ' Keep the last converged lower value only as diagnostic history.
    P3FosInterpretation = "UNDETERMINED"
    P3FosBracket = False: P3FosFail = 0#: P3FosMid = 0#: P3FosWidth = 0#: FSS = 0#
    P3SrmUpper = 0#: P3SrmSnapReady = False: P7FosStalledFs = 0#
    If P3SrmTrialClassification = "NONE" Then P3SrmTrialClassification = "NUMERICAL_FAILURE"
    P3SrmNote = "SRMを含む解析が停止したため安全率は未確定。" & AnalysisMessage
    P6SolverEvent "SRM_RUN_INVALID", "stage=" & CStr(P3RunLogStageNo) & ";kind=" & P3RunLogKind & ";cause=" & P3FailureKind
  End If
  Exit Function
End Function
Public Sub P2LogMaterialStatus(ByVal eventName As String, ByRef x As P2_MaterialPointInput, ByRef y As P2_MaterialPointOutput, ByVal gp As Long)
  Dim detail As String, i As Long
  detail = "element=" & CStr(FailureElement + 1) & ";gp=" & CStr(gp) & ";code=" & CStr(y.failureCode) & ";stress_converged=" & CStr(y.converged) & ";correction_only=" & CStr(y.TangentCorrectionOnly) & ";substeps=" & CStr(y.UsedSubsteps)
  detail = detail & ";young=" & CStr(x.young) & ";nu=" & CStr(x.Poisson) & ";phi=" & CStr(x.frictionAngle) & ";c=" & CStr(x.cohesion) & ";psi=" & CStr(x.dilationAngle) & ";preferred=" & CStr(x.PreferredSubsteps)
  For i = 0 To 3: detail = detail & ";previous" & CStr(i) & "=" & CStr(x.PreviousStress(i)): Next i
  For i = 0 To 2: detail = detail & ";strain" & CStr(i) & "=" & CStr(x.StrainIncrement(i)): Next i
  P6SolverEvent eventName, detail & ";message=" & y.failureMessage
End Sub

Public Sub P2ResetOutput(ByRef outputState As P2_MaterialPointOutput)
  Dim i As Long, j As Long
  For i = 0 To 3
    outputState.TrialStress(i) = 0#
    outputState.Stress(i) = 0#
    outputState.PlasticStrain(i) = 0#
  Next i
  For i = 0 To 2
    For j = 0 To 2
      outputState.tangent(i, j) = 0#
    Next j
  Next i
  outputState.PlasticMultiplier = 0#
  outputState.TrialYieldFunction = 0#
  outputState.YieldFunction = 0#
  outputState.PrincipalStress(0) = 0#
  outputState.PrincipalStress(1) = 0#
  outputState.PrincipalStress(2) = 0#
  outputState.principalAngle = 0#
  outputState.yielded = False
  outputState.PlasticOccurred = False
  outputState.converged = False
  outputState.Elastic = False
  outputState.failureCode = 0
  outputState.failureMessage = vbNullString
  outputState.iterations = 0
  outputState.UsedSubsteps = 0
  outputState.AlgorithmicTangentReady = False
  outputState.TangentCorrectionOnly = False
End Sub

Public Function P2IsFinite(ByVal value As Double) As Boolean
  P2IsFinite = False
  If value <> value Then Exit Function
  If Abs(value) > 1E+300 Then Exit Function
  P2IsFinite = True
End Function

Private Function P2Atan2(ByVal yValue As Double, ByVal xValue As Double) As Double
  If xValue > 0# Then
    P2Atan2 = Atn(yValue / xValue)
  ElseIf xValue < 0# Then
    If yValue >= 0# Then
      P2Atan2 = Atn(yValue / xValue) + 3.14159265358979
    Else
      P2Atan2 = Atn(yValue / xValue) - 3.14159265358979
    End If
  ElseIf yValue > 0# Then
    P2Atan2 = 1.5707963267949
  ElseIf yValue < 0# Then
    P2Atan2 = -1.5707963267949
  Else
    P2Atan2 = 0#
  End If
End Function

Private Sub P2SortPrincipal3(ByVal value1 As Double, ByVal value2 As Double, ByVal value3 As Double, ByRef maximumValue As Double, ByRef middleValue As Double, ByRef minimumValue As Double, ByRef maximumMode As Long, ByRef minimumMode As Long)
  Dim values(1 To 3) As Double, modes(1 To 3) As Long
  Dim i As Long, j As Long, tempValue As Double, tempMode As Long
  values(1) = value1: modes(1) = 1
  values(2) = value2: modes(2) = 2
  values(3) = value3: modes(3) = 3
  For i = 1 To 2
    For j = i + 1 To 3
      If values(i) < values(j) Then
        tempValue = values(i): values(i) = values(j): values(j) = tempValue
        tempMode = modes(i): modes(i) = modes(j): modes(j) = tempMode
      End If
    Next j
  Next i
  maximumValue = values(1)
  middleValue = values(2)
  minimumValue = values(3)
  maximumMode = modes(1)
  minimumMode = modes(3)
End Sub

Public Function P2VonMises3D(ByVal stressX As Double, ByVal stressY As Double, ByVal stressZ As Double, ByVal shearXY As Double) As Double
  P2VonMises3D = Sqr(0.5 * ((stressX - stressY) ^ 2 + (stressY - stressZ) ^ 2 + (stressZ - stressX) ^ 2) + 3# * shearXY ^ 2)
End Function

Private Function P2EvaluateYield(ByVal sx As Double, ByVal sy As Double, ByVal sz As Double, ByVal txy As Double, ByVal sinPhi As Double, ByVal cohesion As Double, ByVal cosPhi As Double, ByRef yieldValue As Double, ByRef sigmaMax As Double, ByRef sigmaMid As Double, ByRef sigmaMin As Double, ByRef principalAngle As Double, ByRef radius As Double, ByRef maximumMode As Long, ByRef minimumMode As Long) As Boolean
  Dim meanStress As Double, deviatoricNormal As Double
  Dim planeSigma1 As Double, planeSigma2 As Double
  On Error GoTo Failed
  meanStress = 0.5 * (sx + sy)
  deviatoricNormal = 0.5 * (sx - sy)
  radius = Sqr(deviatoricNormal * deviatoricNormal + txy * txy)
  planeSigma1 = meanStress + radius
  planeSigma2 = meanStress - radius
  principalAngle = 0.5 * P2Atan2(2# * txy, sx - sy)
  P2SortPrincipal3 planeSigma1, planeSigma2, sz, sigmaMax, sigmaMid, sigmaMin, maximumMode, minimumMode
  yieldValue = sigmaMax - sigmaMin - (sigmaMax + sigmaMin) * sinPhi - 2# * cohesion * cosPhi
  If Not P2IsFinite(yieldValue) Then Exit Function
  If Not P2IsFinite(sigmaMax) Then Exit Function
  If Not P2IsFinite(sigmaMid) Then Exit Function
  If Not P2IsFinite(sigmaMin) Then Exit Function
  If Not P2IsFinite(principalAngle) Then Exit Function
  P2EvaluateYield = True
  Exit Function
Failed:
  P2EvaluateYield = False
End Function

Private Sub P2FlowGradients3D(ByVal principalAngle As Double, ByVal stressX As Double, ByVal stressY As Double, ByVal stressZ As Double, ByVal shearXY As Double, ByVal maximumMode As Long, ByVal minimumMode As Long, ByVal sigmaMaxValue As Double, ByVal sigmaMinValue As Double, ByVal sinPhi As Double, ByVal sinPsi As Double, ByRef nx As Double, ByRef ny As Double, ByRef nz As Double, ByRef nt As Double, ByRef mx As Double, ByRef my As Double, ByRef mz As Double, ByRef mt As Double)
  Dim cAngle As Double, sAngle As Double, c2 As Double, s2 As Double, cs As Double
  Dim n1 As Double, n3 As Double, m1 As Double, m3 As Double
  Dim nPlane1 As Double, nPlane2 As Double, nZValue As Double
  Dim mPlane1 As Double, mPlane2 As Double, mZValue As Double
  Dim meanStress As Double, deviatoricNormal As Double, radiusValue As Double
  Dim principalValue(1 To 3) As Double, i As Long, maxCount As Long, minCount As Long
  Dim tieTolerance As Double, maxWeight As Double, minWeight As Double
  cAngle = Cos(principalAngle)
  sAngle = Sin(principalAngle)
  c2 = cAngle * cAngle
  s2 = sAngle * sAngle
  cs = cAngle * sAngle
  n1 = 1# - sinPhi
  n3 = -1# - sinPhi
  m1 = 1# - sinPsi
  m3 = -1# - sinPsi
  meanStress = 0.5 * (stressX + stressY)
  deviatoricNormal = 0.5 * (stressX - stressY)
  radiusValue = Sqr(deviatoricNormal * deviatoricNormal + shearXY * shearXY)
  principalValue(1) = meanStress + radiusValue
  principalValue(2) = meanStress - radiusValue
  principalValue(3) = stressZ
  tieTolerance = 0.0000000001 * (Abs(sigmaMaxValue) + Abs(sigmaMinValue) + Abs(stressZ) + 1#)
  For i = 1 To 3
    If Abs(principalValue(i) - sigmaMaxValue) <= tieTolerance Then maxCount = maxCount + 1
    If Abs(principalValue(i) - sigmaMinValue) <= tieTolerance Then minCount = minCount + 1
  Next i
  If maxCount < 1 Then maxCount = 1
  If minCount < 1 Then minCount = 1
  nPlane1 = 0#: nPlane2 = 0#: nZValue = 0#
  mPlane1 = 0#: mPlane2 = 0#: mZValue = 0#
  For i = 1 To 3
    If Abs(principalValue(i) - sigmaMaxValue) <= tieTolerance Then
      maxWeight = n1 / maxCount
      If i = 1 Then
        nPlane1 = nPlane1 + maxWeight
        mPlane1 = mPlane1 + m1 / maxCount
      ElseIf i = 2 Then
        nPlane2 = nPlane2 + maxWeight
        mPlane2 = mPlane2 + m1 / maxCount
      Else
        nZValue = nZValue + maxWeight
        mZValue = mZValue + m1 / maxCount
      End If
    End If
    If Abs(principalValue(i) - sigmaMinValue) <= tieTolerance Then
      minWeight = n3 / minCount
      If i = 1 Then
        nPlane1 = nPlane1 + minWeight
        mPlane1 = mPlane1 + m3 / minCount
      ElseIf i = 2 Then
        nPlane2 = nPlane2 + minWeight
        mPlane2 = mPlane2 + m3 / minCount
      Else
        nZValue = nZValue + minWeight
        mZValue = mZValue + m3 / minCount
      End If
    End If
  Next i
  nx = nPlane1 * c2 + nPlane2 * s2
  ny = nPlane1 * s2 + nPlane2 * c2
  nz = nZValue
  nt = 2# * cs * (nPlane1 - nPlane2)
  mx = mPlane1 * c2 + mPlane2 * s2
  my = mPlane1 * s2 + mPlane2 * c2
  mz = mZValue
  mt = 2# * cs * (mPlane1 - mPlane2)
End Sub

Private Sub P2SetFailure(ByRef outputState As P2_MaterialPointOutput, ByVal failureCode As Long, ByVal failureMessage As String)
  outputState.converged = False
  outputState.Elastic = False
  outputState.failureCode = failureCode
  outputState.failureMessage = failureMessage
End Sub

Private Sub P2CopyOutput(ByRef sourceState As P2_MaterialPointOutput, ByRef targetState As P2_MaterialPointOutput)
  Dim i As Long, j As Long
  For i = 0 To 3
    targetState.TrialStress(i) = sourceState.TrialStress(i)
    targetState.Stress(i) = sourceState.Stress(i)
    targetState.PlasticStrain(i) = sourceState.PlasticStrain(i)
  Next i
  For i = 0 To 2
    For j = 0 To 2
      targetState.tangent(i, j) = sourceState.tangent(i, j)
    Next j
  Next i
  targetState.PlasticMultiplier = sourceState.PlasticMultiplier
  targetState.TrialYieldFunction = sourceState.TrialYieldFunction
  targetState.YieldFunction = sourceState.YieldFunction
  targetState.PrincipalStress(0) = sourceState.PrincipalStress(0)
  targetState.PrincipalStress(1) = sourceState.PrincipalStress(1)
  targetState.PrincipalStress(2) = sourceState.PrincipalStress(2)
  targetState.principalAngle = sourceState.principalAngle
  targetState.yielded = sourceState.yielded
  targetState.PlasticOccurred = sourceState.PlasticOccurred
  targetState.converged = sourceState.converged
  targetState.Elastic = sourceState.Elastic
  targetState.failureCode = sourceState.failureCode
  targetState.failureMessage = sourceState.failureMessage
  targetState.iterations = sourceState.iterations
  targetState.UsedSubsteps = sourceState.UsedSubsteps
  targetState.AlgorithmicTangentReady = sourceState.AlgorithmicTangentReady
  targetState.TangentCorrectionOnly = sourceState.TangentCorrectionOnly
End Sub

Private Function P2MaterialConstantsAreValid(ByVal young As Double, ByVal Poisson As Double, ByVal frictionAngle As Double, ByVal cohesion As Double, ByVal dilationAngle As Double, ByVal tolerance As Double, ByRef failMessage As String) As Boolean
  P2MaterialConstantsAreValid = False
  If young <= 0# Then
    failMessage = "ヤング率は正で指定してください。"
    Exit Function
  End If
  If Poisson <= -1# Or Poisson >= 0.5 Then
    failMessage = "ポアソン比が平面ひずみの範囲外です。値=" & Format$(Poisson, "0.##########")
    Exit Function
  End If
  If frictionAngle < 0# Then
    failMessage = "摩擦角は0度以上で指定してください。"
    Exit Function
  End If
  If frictionAngle >= 89.999 Then
    failMessage = "摩擦角が90度以上または特異点に近すぎます。"
    Exit Function
  End If
  If dilationAngle < 0# Then
    failMessage = "ダイレタンシー角は0度以上で指定してください。"
    Exit Function
  End If
  If dilationAngle >= 89.999 Then
    failMessage = "ダイレタンシー角が90度以上または特異点に近すぎます。"
    Exit Function
  End If
  If cohesion < 0# Then
    failMessage = "粘着力は0以上で指定してください。"
    Exit Function
  End If
  If tolerance <= 0# Then
    failMessage = "材料点許容誤差は正で指定してください。"
    Exit Function
  End If
  P2MaterialConstantsAreValid = True
End Function

Private Function P2ValidateInput(ByRef inputState As P2_MaterialPointInput, ByRef outputState As P2_MaterialPointOutput) As Boolean
  Dim i As Long, failMessage As String
  P2ValidateInput = False
  If Not inputState.UseCachedConstants Then
    If Not P2MaterialConstantsAreValid(inputState.young, inputState.Poisson, inputState.frictionAngle, inputState.cohesion, inputState.dilationAngle, inputState.tolerance, failMessage) Then
      P2SetFailure outputState, P2_FAILURE_INVALID_INPUT, failMessage
      Exit Function
    End If
  End If
  For i = 0 To 3
    If Not P2IsFinite(inputState.PreviousStress(i)) Then
      P2SetFailure outputState, P2_FAILURE_INVALID_INPUT, "平面ひずみの確定応力に有限でない値があります。"
      Exit Function
    End If
    If i <= 2 Then
      If Not P2IsFinite(inputState.StrainIncrement(i)) Then
        P2SetFailure outputState, P2_FAILURE_INVALID_INPUT, "面内ひずみ増分に有限でない値があります。"
        Exit Function
      End If
    End If
  Next i
  P2ValidateInput = True
End Function

Private Sub P2PrincipalGradient3D(ByVal principalAngle As Double, ByVal principalMode As Long, ByRef gx As Double, ByRef gy As Double, ByRef gz As Double, ByRef gt As Double)
  Dim cAngle As Double, sAngle As Double
  cAngle = Cos(principalAngle)
  sAngle = Sin(principalAngle)
  gx = 0#: gy = 0#: gz = 0#: gt = 0#
  Select Case principalMode
    Case 1
      gx = cAngle * cAngle
      gy = sAngle * sAngle
      gt = 2# * cAngle * sAngle
    Case 2
      gx = sAngle * sAngle
      gy = cAngle * cAngle
      gt = -2# * cAngle * sAngle
    Case 3
      gz = 1#
  End Select
End Sub

Private Sub P2BuildFaceGradient3D(ByVal principalAngle As Double, ByVal maximumMode As Long, ByVal minimumMode As Long, ByVal sinValue As Double, ByRef gx As Double, ByRef gy As Double, ByRef gz As Double, ByRef gt As Double)
  Dim maxX As Double, maxY As Double, maxZ As Double, maxT As Double
  Dim minX As Double, minY As Double, minZ As Double, minT As Double
  P2PrincipalGradient3D principalAngle, maximumMode, maxX, maxY, maxZ, maxT
  P2PrincipalGradient3D principalAngle, minimumMode, minX, minY, minZ, minT
  gx = (1# - sinValue) * maxX + (-1# - sinValue) * minX
  gy = (1# - sinValue) * maxY + (-1# - sinValue) * minY
  gz = (1# - sinValue) * maxZ + (-1# - sinValue) * minZ
  gt = (1# - sinValue) * maxT + (-1# - sinValue) * minT
End Sub

Private Sub P2ElasticApplyGradient(ByVal gx As Double, ByVal gy As Double, ByVal gz As Double, ByVal gt As Double, ByVal d00 As Double, ByVal d01 As Double, ByVal d22 As Double, ByRef qx As Double, ByRef qy As Double, ByRef qz As Double, ByRef qt As Double)
  qx = d00 * gx + d01 * gy + d01 * gz
  qy = d01 * gx + d00 * gy + d01 * gz
  qz = d01 * gx + d01 * gy + d00 * gz
  qt = d22 * gt
End Sub

Private Function P2ModeValue(ByVal principalMode As Long, ByVal sigmaMaxValue As Double, ByVal sigmaMidValue As Double, ByVal sigmaMinValue As Double) As Double
  Select Case principalMode
    Case 1
      P2ModeValue = sigmaMaxValue
    Case 2
      P2ModeValue = sigmaMidValue
    Case 3
      P2ModeValue = sigmaMinValue
    Case Else
      P2ModeValue = 0#
  End Select
End Function

' Yield of the NEW Mohr-Coulomb face after a corner switch, evaluated at the trial stress (not the old face's yieldTrial).
Private Function P2FaceYieldAtStress(ByVal maximumMode As Long, ByVal minimumMode As Long, ByVal stressX As Double, ByVal stressY As Double, ByVal stressZ As Double, ByVal shearXY As Double, ByVal principalAngle As Double, ByVal sinPhi As Double, ByVal cohesion As Double, ByVal cosPhi As Double) As Double
  Dim sMax As Double, sMin As Double
  sMax = P2PhysicalModeValue(maximumMode, stressX, stressY, stressZ, shearXY, principalAngle)
  sMin = P2PhysicalModeValue(minimumMode, stressX, stressY, stressZ, shearXY, principalAngle)
  P2FaceYieldAtStress = sMax - sMin - (sMax + sMin) * sinPhi - 2# * cohesion * cosPhi
End Function

Private Function P2PhysicalModeValue(ByVal principalMode As Long, ByVal stressX As Double, ByVal stressY As Double, ByVal stressZ As Double, ByVal shearXY As Double, ByVal principalAngle As Double) As Double
  Dim meanStress As Double, deviatoricNormal As Double, cAngle As Double, sAngle As Double
  meanStress = 0.5 * (stressX + stressY)
  deviatoricNormal = 0.5 * (stressX - stressY)
  cAngle = Cos(principalAngle)
  sAngle = Sin(principalAngle)
  Select Case principalMode
    Case 1
      P2PhysicalModeValue = meanStress + deviatoricNormal * (cAngle * cAngle - sAngle * sAngle) + 2# * shearXY * cAngle * sAngle
    Case 2
      P2PhysicalModeValue = meanStress - deviatoricNormal * (cAngle * cAngle - sAngle * sAngle) - 2# * shearXY * cAngle * sAngle
    Case 3
      P2PhysicalModeValue = stressZ
    Case Else
      P2PhysicalModeValue = 0#
  End Select
End Function

Private Function P2TryEdgeReturn(ByRef inputState As P2_MaterialPointInput, ByVal trialSx As Double, ByVal trialSy As Double, ByVal trialSz As Double, ByVal trialTxy As Double, ByVal d00 As Double, ByVal d01 As Double, ByVal d22 As Double, ByVal sinPhi As Double, ByVal cosPhi As Double, ByVal sinPsi As Double, ByVal principalAngle As Double, ByVal trialSigmaMax As Double, ByVal trialSigmaMid As Double, ByVal trialSigmaMin As Double, ByVal initialMaximumMode As Long, ByVal initialMinimumMode As Long, ByVal currentMaximumMode As Long, ByVal currentMinimumMode As Long, ByRef outputState As P2_MaterialPointOutput) As Boolean
  Dim middleMode As Long, edgeModeA As Long, edgeModeB As Long, edgeModeC As Long
  Dim upperEdge As Boolean, lowerEdge As Boolean
  Dim valueA As Double, valueB As Double, valueC As Double
  Dim yieldAtTrial As Double, equalityAtTrial As Double
  Dim n1x As Double, n1y As Double, n1z As Double, n1t As Double
  Dim m1x As Double, m1y As Double, m1z As Double, m1t As Double
  Dim n2x As Double, n2y As Double, n2z As Double, n2t As Double
  Dim m2x As Double, m2y As Double, m2z As Double, m2t As Double
  Dim eqx As Double, eqy As Double, eqz As Double, eqt As Double
  Dim q1x As Double, q1y As Double, q1z As Double, q1t As Double
  Dim q2x As Double, q2y As Double, q2z As Double, q2t As Double
  Dim a11 As Double, a12 As Double, a21 As Double, a22 As Double, determinant As Double
  Dim lambda1 As Double, lambda2 As Double, lambdaTolerance As Double
  Dim stressX As Double, stressY As Double, stressZ As Double, shearXY As Double
  Dim finalYield As Double, finalMax As Double, finalMid As Double, finalMin As Double
  Dim finalAngle As Double, finalRadius As Double, finalMaxMode As Long, finalMinMode As Long
  Dim correctedA As Double, correctedB As Double, correctedC As Double, edgeTolerance As Double
  Dim elasticMap(0 To 3, 0 To 2) As Double
  Dim b1 As Double, b2 As Double, dl1 As Double, dl2 As Double
  Dim col As Long
  On Error GoTo Failed
  P2TryEdgeReturn = False
  middleMode = 6 - initialMaximumMode - initialMinimumMode
  If currentMaximumMode <> initialMaximumMode And currentMinimumMode = initialMinimumMode Then
    upperEdge = True
  ElseIf currentMinimumMode <> initialMinimumMode And currentMaximumMode = initialMaximumMode Then
    lowerEdge = True
  Else
    Exit Function
  End If
  edgeModeA = initialMaximumMode
  edgeModeB = middleMode
  edgeModeC = initialMinimumMode
  valueA = P2PhysicalModeValue(edgeModeA, trialSx, trialSy, trialSz, trialTxy, principalAngle)
  valueB = P2PhysicalModeValue(edgeModeB, trialSx, trialSy, trialSz, trialTxy, principalAngle)
  valueC = P2PhysicalModeValue(edgeModeC, trialSx, trialSy, trialSz, trialTxy, principalAngle)
  yieldAtTrial = valueA - valueC - (valueA + valueC) * sinPhi - 2# * inputState.cohesion * cosPhi
  If upperEdge Then
    equalityAtTrial = valueA - valueB
  Else
    equalityAtTrial = valueB - valueC
  End If
  P2BuildFaceGradient3D principalAngle, edgeModeA, edgeModeC, sinPhi, n1x, n1y, n1z, n1t
  P2BuildFaceGradient3D principalAngle, edgeModeA, edgeModeC, sinPsi, m1x, m1y, m1z, m1t
  If upperEdge Then
    P2BuildFaceGradient3D principalAngle, edgeModeB, edgeModeC, sinPhi, n2x, n2y, n2z, n2t
    P2BuildFaceGradient3D principalAngle, edgeModeB, edgeModeC, sinPsi, m2x, m2y, m2z, m2t
    P2PrincipalGradient3D principalAngle, edgeModeA, eqx, eqy, eqz, eqt
    P2PrincipalGradient3D principalAngle, edgeModeB, b1, b2, dl1, dl2
    eqx = eqx - b1: eqy = eqy - b2: eqz = eqz - dl1: eqt = eqt - dl2
  Else
    P2BuildFaceGradient3D principalAngle, edgeModeA, edgeModeB, sinPhi, n2x, n2y, n2z, n2t
    P2BuildFaceGradient3D principalAngle, edgeModeA, edgeModeB, sinPsi, m2x, m2y, m2z, m2t
    P2PrincipalGradient3D principalAngle, edgeModeB, eqx, eqy, eqz, eqt
    P2PrincipalGradient3D principalAngle, edgeModeC, b1, b2, dl1, dl2
    eqx = eqx - b1: eqy = eqy - b2: eqz = eqz - dl1: eqt = eqt - dl2
  End If
  P2ElasticApplyGradient m1x, m1y, m1z, m1t, d00, d01, d22, q1x, q1y, q1z, q1t
  P2ElasticApplyGradient m2x, m2y, m2z, m2t, d00, d01, d22, q2x, q2y, q2z, q2t
  a11 = n1x * q1x + n1y * q1y + n1z * q1z + n1t * q1t
  a12 = n1x * q2x + n1y * q2y + n1z * q2z + n1t * q2t
  a21 = eqx * q1x + eqy * q1y + eqz * q1z + eqt * q1t
  a22 = eqx * q2x + eqy * q2y + eqz * q2z + eqt * q2t
  determinant = a11 * a22 - a12 * a21
  If Abs(determinant) <= 0.00000000000001 * (Abs(a11) + Abs(a12) + Abs(a21) + Abs(a22) + 1#) Then Exit Function
  lambda1 = (yieldAtTrial * a22 - a12 * equalityAtTrial) / determinant
  lambda2 = (a11 * equalityAtTrial - a21 * yieldAtTrial) / determinant
  lambdaTolerance = 0.0000000001 * (Abs(yieldAtTrial) + Abs(equalityAtTrial) + 1#)
  If lambda1 < -lambdaTolerance Or lambda2 < -lambdaTolerance Then Exit Function
  If lambda1 < 0# Then lambda1 = 0#
  If lambda2 < 0# Then lambda2 = 0#
  stressX = trialSx - lambda1 * q1x - lambda2 * q2x
  stressY = trialSy - lambda1 * q1y - lambda2 * q2y
  stressZ = trialSz - lambda1 * q1z - lambda2 * q2z
  shearXY = trialTxy - lambda1 * q1t - lambda2 * q2t
  If Not P2EvaluateYield(stressX, stressY, stressZ, shearXY, sinPhi, inputState.cohesion, cosPhi, finalYield, finalMax, finalMid, finalMin, finalAngle, finalRadius, finalMaxMode, finalMinMode) Then Exit Function
  correctedA = P2PhysicalModeValue(edgeModeA, stressX, stressY, stressZ, shearXY, finalAngle)
  correctedB = P2PhysicalModeValue(edgeModeB, stressX, stressY, stressZ, shearXY, finalAngle)
  correctedC = P2PhysicalModeValue(edgeModeC, stressX, stressY, stressZ, shearXY, finalAngle)
  edgeTolerance = inputState.tolerance * (Abs(finalMax) + Abs(finalMin) + 2# * inputState.cohesion * cosPhi + 1#) * 10#
  If Abs(finalYield) > edgeTolerance Then Exit Function
  If upperEdge Then
    If Abs(correctedA - correctedB) > edgeTolerance Or correctedB < correctedC - edgeTolerance Then Exit Function
  Else
    If correctedA < correctedB - edgeTolerance Or Abs(correctedB - correctedC) > edgeTolerance Then Exit Function
  End If
  elasticMap(0, 0) = d00: elasticMap(0, 1) = d01: elasticMap(0, 2) = 0#
  elasticMap(1, 0) = d01: elasticMap(1, 1) = d00: elasticMap(1, 2) = 0#
  elasticMap(2, 0) = d01: elasticMap(2, 1) = d01: elasticMap(2, 2) = 0#
  elasticMap(3, 0) = 0#: elasticMap(3, 1) = 0#: elasticMap(3, 2) = d22
  For col = 0 To 2
    b1 = n1x * elasticMap(0, col) + n1y * elasticMap(1, col) + n1z * elasticMap(2, col) + n1t * elasticMap(3, col)
    b2 = eqx * elasticMap(0, col) + eqy * elasticMap(1, col) + eqz * elasticMap(2, col) + eqt * elasticMap(3, col)
    dl1 = (a22 * b1 - a12 * b2) / determinant
    dl2 = (-a21 * b1 + a11 * b2) / determinant
    outputState.tangent(0, col) = elasticMap(0, col) - q1x * dl1 - q2x * dl2
    outputState.tangent(1, col) = elasticMap(1, col) - q1y * dl1 - q2y * dl2
    outputState.tangent(2, col) = elasticMap(3, col) - q1t * dl1 - q2t * dl2
  Next col
  outputState.Stress(0) = stressX
  outputState.Stress(1) = stressY
  outputState.Stress(2) = shearXY
  outputState.Stress(3) = stressZ
  outputState.PlasticStrain(0) = lambda1 * m1x + lambda2 * m2x
  outputState.PlasticStrain(1) = lambda1 * m1y + lambda2 * m2y
  outputState.PlasticStrain(2) = lambda1 * m1t + lambda2 * m2t
  outputState.PlasticStrain(3) = lambda1 * m1z + lambda2 * m2z
  outputState.PlasticMultiplier = lambda1 + lambda2
  outputState.PrincipalStress(0) = finalMax
  outputState.PrincipalStress(1) = finalMid
  outputState.PrincipalStress(2) = finalMin
  outputState.principalAngle = finalAngle * 180# / 3.14159265358979
  outputState.YieldFunction = finalYield
  outputState.yielded = True
  outputState.Elastic = False
  outputState.converged = True
  outputState.failureCode = 0
  outputState.failureMessage = "Mohr-Coulomb 3Dエッジリターン。"
  outputState.iterations = 1
  P2TryEdgeReturn = True
  Exit Function
Failed:
  P2TryEdgeReturn = False
End Function

Private Function P2IsStressAtVertex(ByVal sx As Double, ByVal sy As Double, ByVal sz As Double, ByVal txy As Double, ByVal vertexStress As Double, ByVal toleranceValue As Double, ByVal scaleValue As Double) As Boolean
  Dim residualValue As Double
  residualValue = Abs(sx - vertexStress) + Abs(sy - vertexStress) + Abs(sz - vertexStress) + Abs(txy)
  P2IsStressAtVertex = (residualValue <= toleranceValue * scaleValue * 100#)
End Function

Private Sub P2ComplianceFromStressDelta(ByVal youngModulus As Double, ByVal poissonRatio As Double, ByVal shearModulus As Double, ByVal deltaSx As Double, ByVal deltaSy As Double, ByVal deltaSz As Double, ByVal deltaTxy As Double, ByRef elasticEx As Double, ByRef elasticEy As Double, ByRef elasticEz As Double, ByRef elasticGamma As Double)
  elasticEx = (deltaSx - poissonRatio * (deltaSy + deltaSz)) / youngModulus
  elasticEy = (deltaSy - poissonRatio * (deltaSx + deltaSz)) / youngModulus
  elasticEz = (deltaSz - poissonRatio * (deltaSx + deltaSy)) / youngModulus
  If Abs(shearModulus) <= 1E-30 Then
    elasticGamma = 0#
  Else
    elasticGamma = deltaTxy / shearModulus
  End If
End Sub

Private Function P2PlasticStrainInVertexCone(ByVal sinPsi As Double, ByVal plasticEx As Double, ByVal plasticEy As Double, ByVal plasticGamma As Double, ByVal plasticEz As Double, ByRef multiplierSum As Double) As Boolean
  Dim centerValue As Double, radiusValue As Double, maximumValue As Double, minimumValue As Double
  Dim plasticNorm As Double, traceValue As Double, roundoff As Double
  multiplierSum = 0#
  plasticNorm = Abs(plasticEx) + Abs(plasticEy) + Abs(plasticGamma) + Abs(plasticEz)
  If plasticNorm <= 1E-30 Then P2PlasticStrainInVertexCone = True: Exit Function
  centerValue = 0.5 * (plasticEx + plasticEy)
  radiusValue = 0.5 * Sqr((plasticEx - plasticEy) ^ 2 + plasticGamma ^ 2)
  maximumValue = centerValue + radiusValue: minimumValue = centerValue - radiusValue
  If plasticEz > maximumValue Then maximumValue = plasticEz
  If plasticEz < minimumValue Then minimumValue = plasticEz
  traceValue = plasticEx + plasticEy + plasticEz
  If sinPsi = 0# Then
    ' At zero dilation the cone is the traceless plane. The multiplier sum
    ' is not unique; use its nonnegative minimum, not a strain norm.
    If Abs(traceValue) > 0.00000001 * (plasticNorm + 0.000000000001) Then Exit Function
    multiplierSum = maximumValue
    If -minimumValue > multiplierSum Then multiplierSum = -minimumValue
    If multiplierSum < 0# Then multiplierSum = 0#
    P2PlasticStrainInVertexCone = True
  ElseIf sinPsi > 0# Then
    multiplierSum = -traceValue / (2# * sinPsi)
    If multiplierSum < 0# Or Not P2IsFinite(multiplierSum) Then Exit Function
    ' Exact closed permutahedron section of the six normalized flow rays.
    ' Avoid A^T A, whose condition number grows as 1/sin(psi)^2.
    ' Only binary64 roundoff is allowed at its boundary, not a looser cone.
    roundoff = 1.4210854715202E-14 * (plasticNorm + multiplierSum)
    P2PlasticStrainInVertexCone = (maximumValue <= (1# - sinPsi) * multiplierSum + roundoff And minimumValue >= (-1# - sinPsi) * multiplierSum - roundoff)
  End If
End Function

Private Function P2StrictVertexConeInterior(ByVal sinPsi As Double, ByVal ex As Double, ByVal ey As Double, ByVal gammaXY As Double, ByVal ez As Double, ByVal tolerance As Double, ByVal stressScale As Double, ByVal young As Double) As Boolean
  Dim multiplierSum As Double, centerValue As Double, radiusValue As Double, maximumValue As Double, minimumValue As Double, margin As Double
  If sinPsi <= 0.000000000001 Then Exit Function
  multiplierSum = -(ex + ey + ez) / (2# * sinPsi)
  If multiplierSum <= 0# Or Not P2IsFinite(multiplierSum) Then Exit Function
  centerValue = 0.5 * (ex + ey)
  radiusValue = 0.5 * Sqr((ex - ey) * (ex - ey) + gammaXY * gammaXY)
  maximumValue = centerValue + radiusValue: minimumValue = centerValue - radiusValue
  If ez > maximumValue Then maximumValue = ez
  If ez < minimumValue Then minimumValue = ez
  margin = 0.00000001 * (Abs(ex) + Abs(ey) + Abs(gammaXY) + Abs(ez) + multiplierSum) + tolerance * stressScale / young
  ' The cone section is the permutahedron of (1-sinPsi,0,-1-sinPsi).
  ' Strict max/min inequalities put the plastic principal strains in its interior.
  P2StrictVertexConeInterior = (maximumValue < (1# - sinPsi) * multiplierSum - margin And minimumValue > (-1# - sinPsi) * multiplierSum + margin)
End Function

Private Function P2TryVertexReturn(ByRef inputState As P2_MaterialPointInput, ByVal trialSx As Double, ByVal trialSy As Double, ByVal trialSz As Double, ByVal trialTxy As Double, ByVal d00 As Double, ByVal d01 As Double, ByVal d22 As Double, ByVal sinPhi As Double, ByVal cosPhi As Double, ByVal sinPsi As Double, ByRef outputState As P2_MaterialPointOutput) As Boolean
  Dim vertexStress As Double, trialMean As Double, scaleValue As Double
  Dim deltaSx As Double, deltaSy As Double, deltaSz As Double, deltaTxy As Double
  Dim plasticEx As Double, plasticEy As Double, plasticEz As Double, plasticGamma As Double
  Dim plasticVol As Double, plasticNorm As Double, multiplierSum As Double
  Dim checkSx As Double, checkSy As Double, checkSz As Double, checkTxy As Double
  Dim residualValue As Double
  P2TryVertexReturn = False
  If sinPhi <= 0.000000000001 Then Exit Function
  If inputState.young <= 0# Then Exit Function
  vertexStress = -inputState.cohesion * cosPhi / sinPhi
  trialMean = (trialSx + trialSy + trialSz) / 3#
  scaleValue = Abs(vertexStress) + Abs(trialMean) + Abs(inputState.cohesion) + 1#
  ' 圧縮正では頂点より引張側（平均がより小さい）だけが頂点錐の補空間。
  If trialMean > vertexStress + inputState.tolerance * scaleValue Then Exit Function
  deltaSx = trialSx - vertexStress
  deltaSy = trialSy - vertexStress
  deltaSz = trialSz - vertexStress
  deltaTxy = trialTxy
  P2ComplianceFromStressDelta inputState.young, inputState.Poisson, d22, deltaSx, deltaSy, deltaSz, deltaTxy, plasticEx, plasticEy, plasticEz, plasticGamma
  plasticVol = plasticEx + plasticEy + plasticEz
  plasticNorm = Abs(plasticEx) + Abs(plasticEy) + Abs(plasticEz) + Abs(plasticGamma)
  If plasticNorm < 1# Then plasticNorm = 1#
  If inputState.CohesionlessTensionApex And inputState.cohesion = 0# And Abs(sinPsi) <= 0.000000000001 And plasticVol < 0# Then
    ' Composite apex flow: six zero-volume shear rays plus the three
    ' associated zero-tension normals. Isotropic tension supplies -tr(ep);
    ' the remaining traceless principal strain is a nonnegative sum of
    ' (1,0,-1) permutations. No shear dilation or strength is introduced.
    Dim epMean As Double, epCenter As Double, epRadius As Double
    epMean = plasticVol / 3#: epCenter = 0.5 * (plasticEx + plasticEy)
    epRadius = 0.5 * Sqr((plasticEx - plasticEy) ^ 2 + plasticGamma ^ 2)
    multiplierSum = -plasticVol + 0.5 * (Abs(epCenter + epRadius - epMean) + Abs(epCenter - epRadius - epMean) + Abs(plasticEz - epMean))
  Else
  If Abs(sinPsi) <= 0.000000000001 Then
    If Abs(plasticVol) > 0.000000001 * plasticNorm And Abs(plasticVol) > inputState.tolerance Then Exit Function
  End If
  If Not P2PlasticStrainInVertexCone(sinPsi, plasticEx, plasticEy, plasticGamma, plasticEz, multiplierSum) Then Exit Function
  End If
  checkSx = inputState.PreviousStress(0) + d00 * (inputState.StrainIncrement(0) - plasticEx) + d01 * (inputState.StrainIncrement(1) - plasticEy) + d01 * (0# - plasticEz)
  checkSy = inputState.PreviousStress(1) + d01 * (inputState.StrainIncrement(0) - plasticEx) + d00 * (inputState.StrainIncrement(1) - plasticEy) + d01 * (0# - plasticEz)
  checkSz = inputState.PreviousStress(3) + d01 * (inputState.StrainIncrement(0) - plasticEx) + d01 * (inputState.StrainIncrement(1) - plasticEy) + d00 * (0# - plasticEz)
  checkTxy = inputState.PreviousStress(2) + d22 * (inputState.StrainIncrement(2) - plasticGamma)
  residualValue = Abs(checkSx - vertexStress) + Abs(checkSy - vertexStress) + Abs(checkSz - vertexStress) + Abs(checkTxy)
  If residualValue > 0.00000001 * scaleValue Then Exit Function
  outputState.Stress(0) = vertexStress
  outputState.Stress(1) = vertexStress
  outputState.Stress(2) = 0#
  outputState.Stress(3) = vertexStress
  outputState.PlasticStrain(0) = plasticEx
  outputState.PlasticStrain(1) = plasticEy
  outputState.PlasticStrain(2) = plasticGamma
  outputState.PlasticStrain(3) = plasticEz
  outputState.PlasticMultiplier = multiplierSum
  outputState.tangent(0, 0) = 0#: outputState.tangent(0, 1) = 0#: outputState.tangent(0, 2) = 0#
  outputState.tangent(1, 0) = 0#: outputState.tangent(1, 1) = 0#: outputState.tangent(1, 2) = 0#
  outputState.tangent(2, 0) = 0#: outputState.tangent(2, 1) = 0#: outputState.tangent(2, 2) = 0#
  outputState.PrincipalStress(0) = vertexStress
  outputState.PrincipalStress(1) = vertexStress
  outputState.PrincipalStress(2) = vertexStress
  outputState.principalAngle = 0#
  outputState.YieldFunction = 0#
  outputState.yielded = True
  outputState.Elastic = False
  outputState.converged = True
  outputState.failureCode = P2_FAILURE_VERTEX
  outputState.failureMessage = "Mohr-Coulomb 3D頂点への整合戻し。"
  ' The associated apex map is constant on a full-dimensional flow cone.
  ' Its zero tangent is also a valid limiting derivative at the cone boundary.
  ' Cross-boundary finite differences mix different return regions/columns
  ' and need not produce one symmetric generalized derivative there.
  If sinPsi > 0.000000000001 And Abs(inputState.frictionAngle - inputState.dilationAngle) <= 0.000000000001 Then
    outputState.AlgorithmicTangentReady = True
  Else
    outputState.AlgorithmicTangentReady = P2StrictVertexConeInterior(sinPsi, plasticEx, plasticEy, plasticGamma, plasticEz, inputState.tolerance, scaleValue, inputState.young)
  End If
  If inputState.CohesionlessTensionApex And inputState.cohesion = 0# And Abs(sinPsi) <= 0.000000000001 Then
    ' The tensile composite cone has a full-dimensional interior even when
    ' shear dilation is zero. Its constant zero-stress map supplies the zero
    ' limiting Jacobian at the traceless boundary as well. Columnwise central
    ' differences there mix incompatible return regions; roundoff in tr(ep)
    ' must not switch between that mixture and this valid limiting Jacobian.
    outputState.AlgorithmicTangentReady = True
    outputState.failureMessage = "Cohesionless zero-dilation shear / zero-tension composite apex."
  End If
  outputState.iterations = 1
  P2TryVertexReturn = True
End Function

Private Function P2FillSpectralTangent(ByRef nFace() As Double, ByRef qFace() As Double, ByRef activeMatrix() As Double, ByVal count As Long, ByRef rankMode() As Long, ByRef physicalTrial() As Double, ByRef physicalCorrected() As Double, ByVal trialAngle As Double, ByVal d00 As Double, ByVal d01 As Double, ByVal d22 As Double, ByRef outputState As P2_MaterialPointOutput) As Boolean
  ' Derivative of the selected return region in the fixed trial eigenbasis.
  ' A = I - C*M*(N^T*C*M)^-1*N^T. Include the trial-eigenvector rotation.
  Dim inverseH(0 To 1, 0 To 1) As Double, aPrincipal(0 To 2, 0 To 2) As Double
  Dim trialDerivative(0 To 2) As Double, rankedDerivative(0 To 2) As Double, returnedDerivative(0 To 2) As Double, physicalDerivative(0 To 2) As Double
  Dim tangent(0 To 2, 0 To 2) As Double
  Dim i As Long, j As Long, f As Long, g As Long, col As Long
  Dim determinant As Double, c As Double, sn As Double, dsx As Double, dsy As Double, dt As Double, dsz As Double, angleDerivative As Double, planeGap As Double
  P2FillSpectralTangent = False
  On Error GoTo Failed
  planeGap = physicalTrial(0) - physicalTrial(1)
  If planeGap <= 0.000000000001 * (Abs(physicalTrial(0)) + Abs(physicalTrial(1)) + 1#) Then Exit Function
  If count = 1 Then
    inverseH(0, 0) = 1# / activeMatrix(0, 0)
  Else
    determinant = activeMatrix(0, 0) * activeMatrix(1, 1) - activeMatrix(0, 1) * activeMatrix(1, 0)
    inverseH(0, 0) = activeMatrix(1, 1) / determinant
    inverseH(0, 1) = -activeMatrix(0, 1) / determinant
    inverseH(1, 0) = -activeMatrix(1, 0) / determinant
    inverseH(1, 1) = activeMatrix(0, 0) / determinant
  End If
  For i = 0 To 2
    For j = 0 To 2
      If i = j Then aPrincipal(i, j) = 1#
      For f = 0 To count - 1
        For g = 0 To count - 1
          aPrincipal(i, j) = aPrincipal(i, j) - qFace(i, f) * inverseH(f, g) * nFace(j, g)
        Next g
      Next f
    Next j
  Next i
  c = Cos(trialAngle): sn = Sin(trialAngle)
  For col = 0 To 2
    dsx = 0#: dsy = 0#: dt = 0#: dsz = 0#
    If col = 0 Then dsx = d00: dsy = d01: dsz = d01
    If col = 1 Then dsx = d01: dsy = d00: dsz = d01
    If col = 2 Then dt = d22
    trialDerivative(0) = c * c * dsx + sn * sn * dsy + 2# * c * sn * dt
    trialDerivative(1) = sn * sn * dsx + c * c * dsy - 2# * c * sn * dt
    trialDerivative(2) = dsz
    For i = 0 To 2: rankedDerivative(i) = trialDerivative(rankMode(i)): Next i
    For i = 0 To 2
      returnedDerivative(i) = 0#
      For j = 0 To 2: returnedDerivative(i) = returnedDerivative(i) + aPrincipal(i, j) * rankedDerivative(j): Next j
      physicalDerivative(rankMode(i)) = returnedDerivative(i)
    Next i
    angleDerivative = (c * sn * (dsy - dsx) + (c * c - sn * sn) * dt) / planeGap
    tangent(0, col) = c * c * physicalDerivative(0) + sn * sn * physicalDerivative(1) + 2# * c * sn * (physicalCorrected(1) - physicalCorrected(0)) * angleDerivative
    tangent(1, col) = sn * sn * physicalDerivative(0) + c * c * physicalDerivative(1) + 2# * c * sn * (physicalCorrected(0) - physicalCorrected(1)) * angleDerivative
    tangent(2, col) = c * sn * (physicalDerivative(0) - physicalDerivative(1)) + (c * c - sn * sn) * (physicalCorrected(0) - physicalCorrected(1)) * angleDerivative
    For i = 0 To 2: If Not P2IsFinite(tangent(i, col)) Then Exit Function
    Next i
  Next col
  For i = 0 To 2
    For j = 0 To 2: outputState.tangent(i, j) = tangent(i, j): Next j
  Next i
  outputState.AlgorithmicTangentReady = True
  P2FillSpectralTangent = True
  Exit Function
Failed:
  Err.Clear
End Function

Private Function P2TrySpectralReturn(ByRef inputState As P2_MaterialPointInput, ByVal trialSx As Double, ByVal trialSy As Double, ByVal trialSz As Double, ByVal trialTxy As Double, ByVal d00 As Double, ByVal d01 As Double, ByVal d22 As Double, ByVal sinPhi As Double, ByVal cosPhi As Double, ByVal sinPsi As Double, ByVal trialAngle As Double, ByRef outputState As P2_MaterialPointOutput) As Boolean
  ' Perfect-plastic multisurface return in the FIXED trial eigenbasis.
  ' Rank-to-physical-mode mapping is retained even when sigma_z is extreme.
  Dim physicalTrial(0 To 2) As Double, rankMode(0 To 2) As Long
  Dim principalTrial(0 To 2) As Double, corrected(0 To 2) As Double, physicalCorrected(0 To 2) As Double
  Dim nFace(0 To 2, 0 To 1) As Double, mFace(0 To 2, 0 To 1) As Double, qFace(0 To 2, 0 To 1) As Double
  Dim activeMatrix(0 To 1, 0 To 1) As Double, faceTrial(0 To 1) As Double, multiplier(0 To 1) As Double
  Dim i As Long, j As Long, f As Long, g As Long, candidate As Long, count As Long, swapMode As Long
  Dim radiusValue As Double, centerValue As Double, determinant As Double, stressTolerance As Double, lambdaTolerance As Double
  Dim stressScale As Double, cAngle As Double, sAngle As Double, finalYield As Double
  Dim maximumValue As Double, middleValue As Double, minimumValue As Double, finalAngle As Double, finalRadius As Double
  Dim edgeRoundoff As Double, returnedEdgeTolerance As Double
  Dim maximumMode As Long, minimumMode As Long, plasticEx As Double, plasticEy As Double, plasticEz As Double, plasticGamma As Double
  Dim stressX As Double, stressY As Double, stressZ As Double, shearXY As Double
  P2TrySpectralReturn = False
  On Error GoTo Failed
  centerValue = 0.5 * (trialSx + trialSy)
  radiusValue = Sqr((0.5 * (trialSx - trialSy)) ^ 2 + trialTxy ^ 2)
  physicalTrial(0) = centerValue + radiusValue: physicalTrial(1) = centerValue - radiusValue: physicalTrial(2) = trialSz
  For i = 0 To 2: rankMode(i) = i: Next i
  For i = 0 To 1
    For j = i + 1 To 2
      If physicalTrial(rankMode(j)) > physicalTrial(rankMode(i)) Then
        swapMode = rankMode(i): rankMode(i) = rankMode(j): rankMode(j) = swapMode
      End If
    Next j
  Next i
  For i = 0 To 2: principalTrial(i) = physicalTrial(rankMode(i)): Next i
  stressScale = Abs(principalTrial(0)) + Abs(principalTrial(2)) + 2# * inputState.cohesion * cosPhi + 1#
  stressTolerance = inputState.tolerance * stressScale * 10#
  lambdaTolerance = 0.000000000001 + inputState.tolerance * stressScale / inputState.young
  cAngle = Cos(trialAngle): sAngle = Sin(trialAngle)
  For candidate = 1 To 3
    Erase nFace: Erase mFace: Erase qFace: Erase activeMatrix: Erase faceTrial: Erase multiplier
    count = 1: If candidate > 1 Then count = 2
    nFace(0, 0) = 1# - sinPhi: nFace(2, 0) = -1# - sinPhi
    mFace(0, 0) = 1# - sinPsi: mFace(2, 0) = -1# - sinPsi
    If candidate = 2 Then
      ' Faces (1,3) and (2,3): corrected ranks 1 and 2 coincide.
      nFace(1, 1) = 1# - sinPhi: nFace(2, 1) = -1# - sinPhi
      mFace(1, 1) = 1# - sinPsi: mFace(2, 1) = -1# - sinPsi
    ElseIf candidate = 3 Then
      ' Faces (1,3) and (1,2): corrected ranks 2 and 3 coincide.
      nFace(0, 1) = 1# - sinPhi: nFace(1, 1) = -1# - sinPhi
      mFace(0, 1) = 1# - sinPsi: mFace(1, 1) = -1# - sinPsi
    End If
    For f = 0 To count - 1
      faceTrial(f) = -2# * inputState.cohesion * cosPhi
      For i = 0 To 2
        faceTrial(f) = faceTrial(f) + nFace(i, f) * principalTrial(i)
        For j = 0 To 2
          If i = j Then
            qFace(i, f) = qFace(i, f) + d00 * mFace(j, f)
          Else
            qFace(i, f) = qFace(i, f) + d01 * mFace(j, f)
          End If
        Next j
      Next i
    Next f
    For f = 0 To count - 1
      For g = 0 To count - 1
        For i = 0 To 2: activeMatrix(f, g) = activeMatrix(f, g) + nFace(i, f) * qFace(i, g): Next i
      Next g
    Next f
    If count = 1 Then
      If Abs(activeMatrix(0, 0)) <= 1E-30 Then GoTo NextCandidate
      multiplier(0) = faceTrial(0) / activeMatrix(0, 0)
    Else
      determinant = activeMatrix(0, 0) * activeMatrix(1, 1) - activeMatrix(0, 1) * activeMatrix(1, 0)
      If Abs(determinant) <= 0.00000000000001 * (Abs(activeMatrix(0, 0) * activeMatrix(1, 1)) + Abs(activeMatrix(0, 1) * activeMatrix(1, 0)) + 1#) Then GoTo NextCandidate
      multiplier(0) = (faceTrial(0) * activeMatrix(1, 1) - faceTrial(1) * activeMatrix(0, 1)) / determinant
      multiplier(1) = (faceTrial(1) * activeMatrix(0, 0) - faceTrial(0) * activeMatrix(1, 0)) / determinant
    End If
    For f = 0 To count - 1
      If Not P2IsFinite(multiplier(f)) Or multiplier(f) < -lambdaTolerance Then GoTo NextCandidate
      If multiplier(f) < 0# Then multiplier(f) = 0#
    Next f
    For i = 0 To 2
      corrected(i) = principalTrial(i)
      For f = 0 To count - 1: corrected(i) = corrected(i) - multiplier(f) * qFace(i, f): Next f
      If Not P2IsFinite(corrected(i)) Then GoTo NextCandidate
    Next i
    If corrected(0) < corrected(1) - stressTolerance Or corrected(1) < corrected(2) - stressTolerance Then GoTo NextCandidate
    For f = 0 To count - 1
      finalYield = -2# * inputState.cohesion * cosPhi
      For i = 0 To 2: finalYield = finalYield + nFace(i, f) * corrected(i): Next i
      If Abs(finalYield) > stressTolerance Then GoTo NextCandidate
    Next f
    For i = 0 To 2: physicalCorrected(rankMode(i)) = corrected(i): Next i
    stressX = physicalCorrected(0) * cAngle ^ 2 + physicalCorrected(1) * sAngle ^ 2
    stressY = physicalCorrected(0) * sAngle ^ 2 + physicalCorrected(1) * cAngle ^ 2
    shearXY = (physicalCorrected(0) - physicalCorrected(1)) * cAngle * sAngle
    stressZ = physicalCorrected(2)
    If Not P2EvaluateYield(stressX, stressY, stressZ, shearXY, sinPhi, inputState.cohesion, cosPhi, finalYield, maximumValue, middleValue, minimumValue, finalAngle, finalRadius, maximumMode, minimumMode) Then GoTo NextCandidate
    If Abs(finalYield) > stressTolerance Then GoTo NextCandidate
    If sinPhi > 0.000000000001 And Abs(maximumValue - minimumValue) <= stressTolerance Then
      ' Coincidence alone is not sufficient: verify the apex flow cone/volume.
      If P2TryVertexReturn(inputState, trialSx, trialSy, trialSz, trialTxy, d00, d01, d22, sinPhi, cosPhi, sinPsi, outputState) Then
        P2TrySpectralReturn = True: Exit Function
      End If
      ' A tolerance-close edge is not necessarily in the apex flow cone.
      ' Its independently validated associated spectral candidate remains valid.
      If Abs(inputState.frictionAngle - inputState.dilationAngle) > 0.000000000001 Then
        ' A valid c=0, psi=0 face/edge can carry a small positive mean stress.
        ' Verify it at returned-stress scale instead of forcing the zero vertex.
        If inputState.cohesion <> 0# Or Abs(sinPsi) > 0.000000000001 Then GoTo NextCandidate
        edgeRoundoff = 1.4210854715202E-14 * stressScale
        If corrected(0) < corrected(1) - edgeRoundoff Or corrected(1) < corrected(2) - edgeRoundoff Then GoTo NextCandidate
        If minimumValue < -edgeRoundoff Then GoTo NextCandidate
        returnedEdgeTolerance = inputState.tolerance * (Abs(maximumValue) + Abs(minimumValue) + 1#) * 10#
        If Abs(finalYield) > returnedEdgeTolerance Then GoTo NextCandidate
        For f = 0 To count - 1
          finalYield = 0#
          For i = 0 To 2: finalYield = finalYield + nFace(i, f) * corrected(i): Next i
          If Abs(finalYield) > returnedEdgeTolerance Then GoTo NextCandidate
        Next f
        If Not P2EvaluateYield(stressX, stressY, stressZ, shearXY, sinPhi, inputState.cohesion, cosPhi, finalYield, maximumValue, middleValue, minimumValue, finalAngle, finalRadius, maximumMode, minimumMode) Then GoTo NextCandidate
      End If
    End If
    P2ComplianceFromStressDelta inputState.young, inputState.Poisson, d22, trialSx - stressX, trialSy - stressY, trialSz - stressZ, trialTxy - shearXY, plasticEx, plasticEy, plasticEz, plasticGamma
    If Abs(sinPsi) <= 0.000000000001 Then
      If Abs(plasticEx + plasticEy + plasticEz) > 0.0000000001 * (Abs(plasticEx) + Abs(plasticEy) + Abs(plasticEz) + Abs(plasticGamma) + 1#) Then GoTo NextCandidate
    End If
    outputState.Stress(0) = stressX: outputState.Stress(1) = stressY: outputState.Stress(2) = shearXY: outputState.Stress(3) = stressZ
    outputState.PlasticStrain(0) = plasticEx: outputState.PlasticStrain(1) = plasticEy: outputState.PlasticStrain(2) = plasticGamma: outputState.PlasticStrain(3) = plasticEz
    outputState.PlasticMultiplier = multiplier(0) + multiplier(1)
    outputState.PrincipalStress(0) = maximumValue: outputState.PrincipalStress(1) = middleValue: outputState.PrincipalStress(2) = minimumValue
    outputState.principalAngle = finalAngle * 180# / 3.14159265358979
    outputState.YieldFunction = finalYield: outputState.yielded = True: outputState.Elastic = False
    outputState.PlasticOccurred = True: outputState.converged = True: outputState.iterations = 1
    ' A regular one-step return has an exact, generally nonsymmetric tangent.
    Call P2FillSpectralTangent(nFace, qFace, activeMatrix, count, rankMode, physicalTrial, physicalCorrected, trialAngle, d00, d01, d22, outputState)
    P2TrySpectralReturn = True: Exit Function
NextCandidate:
  Next candidate
Failed:
  Err.Clear
End Function

Private Function P2MaterialPointUpdateCore(ByRef inputState As P2_MaterialPointInput, ByRef outputState As P2_MaterialPointOutput)
  Dim d00 As Double, d01 As Double, d22 As Double, lameLambda As Double, shearModulus As Double
  Dim sinPhi As Double, cosPhi As Double, sinPsi As Double
  Dim sx As Double, sy As Double, sz As Double, txy As Double
  Dim trialSx As Double, trialSy As Double, trialSz As Double, trialTxy As Double
  Dim yieldTrial As Double, yieldCurrent As Double, yieldScale As Double
  Dim sigmaMax As Double, sigmaMid As Double, sigmaMin As Double, principalAngle As Double, radius As Double
  Dim trialSigmaMax As Double, trialSigmaMid As Double, trialSigmaMin As Double, trialPrincipalAngle As Double
  Dim maximumMode As Long, minimumMode As Long, initialMaximumMode As Long, initialMinimumMode As Long
  Dim nx As Double, ny As Double, nz As Double, nt As Double, mx As Double, my As Double, mz As Double, mt As Double
  Dim qx As Double, qy As Double, qz As Double, qt As Double
  Dim rx As Double, ry As Double, rt As Double, denominator As Double
  Dim lambdaValue As Double, deltaLambda As Double, lambdaTolerance As Double
  Dim iter As Long, maxIterations As Long, faceRestart As Long
  Dim piValue As Double
  On Error GoTo Failed
  P2MaterialPointUpdateCore = False
  piValue = 3.14159265358979
  If inputState.UseCachedConstants Then
    d00 = inputState.CachedElasticD00
    d01 = inputState.CachedElasticD01
    d22 = inputState.CachedElasticD22
    sinPhi = inputState.CachedSinFriction
    cosPhi = inputState.CachedCosFriction
    sinPsi = inputState.CachedSinDilation
  Else
    shearModulus = inputState.young / (2# * (1# + inputState.Poisson))
    lameLambda = inputState.young * inputState.Poisson / ((1# + inputState.Poisson) * (1# - 2# * inputState.Poisson))
    d00 = lameLambda + 2# * shearModulus
    d01 = lameLambda
    d22 = shearModulus
    sinPhi = Sin(inputState.frictionAngle * piValue / 180#)
    cosPhi = Cos(inputState.frictionAngle * piValue / 180#)
    sinPsi = Sin(inputState.dilationAngle * piValue / 180#)
  End If
  trialSx = inputState.PreviousStress(0) + d00 * inputState.StrainIncrement(0) + d01 * inputState.StrainIncrement(1)
  trialSy = inputState.PreviousStress(1) + d01 * inputState.StrainIncrement(0) + d00 * inputState.StrainIncrement(1)
  trialTxy = inputState.PreviousStress(2) + d22 * inputState.StrainIncrement(2)
  trialSz = inputState.PreviousStress(3) + d01 * (inputState.StrainIncrement(0) + inputState.StrainIncrement(1))
  outputState.TrialStress(0) = trialSx
  outputState.TrialStress(1) = trialSy
  outputState.TrialStress(2) = trialTxy
  outputState.TrialStress(3) = trialSz
  If Not P2EvaluateYield(trialSx, trialSy, trialSz, trialTxy, sinPhi, inputState.cohesion, cosPhi, yieldTrial, sigmaMax, sigmaMid, sigmaMin, principalAngle, radius, maximumMode, minimumMode) Then
    P2SetFailure outputState, P2_FAILURE_NONFINITE, "平面ひずみの弾性試行応力または3D降伏関数が有限ではありません。"
    Exit Function
  End If
  outputState.TrialYieldFunction = yieldTrial
  trialSigmaMax = sigmaMax
  trialSigmaMid = sigmaMid
  trialSigmaMin = sigmaMin
  trialPrincipalAngle = principalAngle
  yieldScale = Abs(sigmaMax) + Abs(sigmaMin) + 2# * inputState.cohesion * cosPhi
  If yieldScale < 1# Then yieldScale = 1#
  If yieldTrial <= inputState.tolerance * yieldScale Then
    outputState.Stress(0) = trialSx
    outputState.Stress(1) = trialSy
    outputState.Stress(2) = trialTxy
    outputState.Stress(3) = trialSz
    outputState.tangent(0, 0) = d00: outputState.tangent(0, 1) = d01: outputState.tangent(0, 2) = 0#
    outputState.tangent(1, 0) = d01: outputState.tangent(1, 1) = d00: outputState.tangent(1, 2) = 0#
    outputState.tangent(2, 0) = 0#: outputState.tangent(2, 1) = 0#: outputState.tangent(2, 2) = d22
    outputState.PrincipalStress(0) = sigmaMax
    outputState.PrincipalStress(1) = sigmaMid
    outputState.PrincipalStress(2) = sigmaMin
    outputState.principalAngle = principalAngle * 180# / piValue
    outputState.YieldFunction = yieldTrial
    outputState.yielded = False
    outputState.Elastic = True
    outputState.converged = True
    outputState.iterations = 1
    P2MaterialPointUpdateCore = True
    Exit Function
  End If

  trialPrincipalAngle = principalAngle
  If P2TrySpectralReturn(inputState, trialSx, trialSy, trialSz, trialTxy, d00, d01, d22, sinPhi, cosPhi, sinPsi, trialPrincipalAngle, outputState) Then
    P2MaterialPointUpdateCore = True
    Exit Function
  End If
  If P2TryVertexReturn(inputState, trialSx, trialSy, trialSz, trialTxy, d00, d01, d22, sinPhi, cosPhi, sinPsi, outputState) Then
    P2MaterialPointUpdateCore = True
    Exit Function
  End If
  P2SetFailure outputState, P2_FAILURE_NOT_CONVERGED, "試行主応力基底で面・稜線・頂点の流れ則に適合する戻しがありません。"
  Exit Function
Failed:
  P2SetFailure outputState, P2_FAILURE_NONFINITE, "平面ひずみ材料点更新で算術エラーが発生しました。"
End Function

Private Function P2RunEqualSubsteps(ByRef inputState As P2_MaterialPointInput, ByRef outputState As P2_MaterialPointOutput, ByVal stepCount As Long) As Boolean
  Dim stepInput As P2_MaterialPointInput, stepOutput As P2_MaterialPointOutput
  Dim currentSx As Double, currentSy As Double, currentSz As Double, currentTxy As Double
  Dim stepId As Long, steps As Long
  P2RunEqualSubsteps = False
  steps = stepCount
  If steps < 1 Then steps = 1
  currentSx = inputState.PreviousStress(0)
  currentSy = inputState.PreviousStress(1)
  currentTxy = inputState.PreviousStress(2)
  currentSz = inputState.PreviousStress(3)
  For stepId = 1 To steps
    stepInput = inputState
    stepInput.maxSubsteps = 1
    stepInput.EnableSubstepping = False
    stepInput.PreviousStress(0) = currentSx
    stepInput.PreviousStress(1) = currentSy
    stepInput.PreviousStress(2) = currentTxy
    stepInput.PreviousStress(3) = currentSz
    stepInput.StrainIncrement(0) = inputState.StrainIncrement(0) / steps
    stepInput.StrainIncrement(1) = inputState.StrainIncrement(1) / steps
    stepInput.StrainIncrement(2) = inputState.StrainIncrement(2) / steps
    P2ResetOutput stepOutput
    If Not P2MaterialPointUpdateCore(stepInput, stepOutput) Then
      P2CopyOutput stepOutput, outputState
      Exit Function
    End If
    currentSx = stepOutput.Stress(0)
    currentSy = stepOutput.Stress(1)
    currentTxy = stepOutput.Stress(2)
    currentSz = stepOutput.Stress(3)
  Next stepId
  P2CopyOutput stepOutput, outputState
  outputState.Stress(0) = currentSx
  outputState.Stress(1) = currentSy
  outputState.Stress(2) = currentTxy
  outputState.Stress(3) = currentSz
  outputState.converged = True
  P2RunEqualSubsteps = True
End Function

Private Function P2FiniteDifferenceColumn(ByRef inputState As P2_MaterialPointInput, ByRef baseState As P2_MaterialPointOutput, ByVal stepCount As Long, ByVal col As Long, ByVal h As Double, ByRef columnValue() As Double, ByRef stencilKind As Long) As Boolean
  Dim plusInput As P2_MaterialPointInput, minusInput As P2_MaterialPointInput
  Dim plusOutput As P2_MaterialPointOutput, minusOutput As P2_MaterialPointOutput
  Dim plusOK As Boolean, minusOK As Boolean, row As Long
  stencilKind = 0
  plusInput = inputState: minusInput = inputState
  plusInput.StrainIncrement(col) = plusInput.StrainIncrement(col) + h
  minusInput.StrainIncrement(col) = minusInput.StrainIncrement(col) - h
  plusOK = P2RunEqualSubsteps(plusInput, plusOutput, stepCount)
  minusOK = P2RunEqualSubsteps(minusInput, minusOutput, stepCount)
  If Not plusOK And Not minusOK Then Exit Function
  If plusOK And minusOK Then
    stencilKind = 1
  ElseIf plusOK Then
    stencilKind = 2
  Else
    stencilKind = -2
  End If
  For row = 0 To 2
    If plusOK And minusOK Then
      columnValue(row) = (plusOutput.Stress(row) - minusOutput.Stress(row)) / (2# * h)
    ElseIf plusOK Then
      columnValue(row) = (plusOutput.Stress(row) - baseState.Stress(row)) / h
    Else
      columnValue(row) = (baseState.Stress(row) - minusOutput.Stress(row)) / h
    End If
    If Not P2IsFinite(columnValue(row)) Then Exit Function
  Next row
  P2FiniteDifferenceColumn = True
End Function

Private Function P2FillFiniteDifferenceTangent(ByRef inputState As P2_MaterialPointInput, ByRef outputState As P2_MaterialPointOutput, ByVal stepCount As Long) As Boolean
  Dim trialTangent(0 To 2, 0 To 2) As Double, coarse(0 To 2) As Double, fine(0 To 2) As Double
  Dim col As Long, row As Long, attempt As Long, point As Long, coarseStencil As Long, fineStencil As Long
  Dim h As Double, h0 As Double, hResolution As Double, hLocal As Double, strainScale As Double
  Dim stressScale As Double, resolutionScale As Double, localStressScale As Double, meanValue As Double
  Dim elasticScale As Double, value As Double, derivativeScale As Double, derivativeGap As Double, columnOK As Boolean
  P2FillFiniteDifferenceTangent = False
  strainScale = Abs(inputState.StrainIncrement(0)) + Abs(inputState.StrainIncrement(1)) + Abs(inputState.StrainIncrement(2))
  resolutionScale = 1#: localStressScale = Abs(inputState.cohesion)
  For row = 0 To 3
    If Abs(inputState.PreviousStress(row)) > stressScale Then stressScale = Abs(inputState.PreviousStress(row))
    resolutionScale = resolutionScale + Abs(inputState.PreviousStress(row)) + Abs(outputState.Stress(row))
  Next row
  For point = 0 To 1
    If point = 0 Then
      meanValue = (inputState.PreviousStress(0) + inputState.PreviousStress(1) + inputState.PreviousStress(3)) / 3#
      value = Abs(inputState.PreviousStress(0) - meanValue) + Abs(inputState.PreviousStress(1) - meanValue) + Abs(inputState.PreviousStress(3) - meanValue) + 2# * Abs(inputState.PreviousStress(2))
    Else
      meanValue = (outputState.Stress(0) + outputState.Stress(1) + outputState.Stress(3)) / 3#
      value = Abs(outputState.Stress(0) - meanValue) + Abs(outputState.Stress(1) - meanValue) + Abs(outputState.Stress(3) - meanValue) + 2# * Abs(outputState.Stress(2))
    End If
    If value > localStressScale Then localStressScale = value
  Next point
  elasticScale = inputState.young * (1# - inputState.Poisson) / ((1# + inputState.Poisson) * (1# - 2# * inputState.Poisson))
  If elasticScale <= 0# Or Not P2IsFinite(elasticScale) Then Exit Function
  ' Do not replace a local tangent with a wide secant under high confinement.
  hLocal = 0.001 * localStressScale / elasticScale
  value = 0.001 * strainScale: If value > hLocal Then hLocal = value
  ' Resolve yield tolerances in every replayed step, at BOTH probe widths.
  hResolution = 10000# * inputState.tolerance * resolutionScale * CDbl(stepCount) / inputState.young
  If hResolution <= 0# Or Not P2IsFinite(hResolution) Or hLocal < 2# * hResolution Then Exit Function
  h0 = 0.00001 * strainScale
  value = 0.00000001 * stressScale / inputState.young: If value > h0 Then h0 = value
  If h0 < 2# * hResolution Then h0 = 2# * hResolution
  If h0 > hLocal Then h0 = hLocal
  For col = 0 To 2
    h = h0: columnOK = False
    For attempt = 0 To 31
      If h < 2# * hResolution Then Exit For
      If P2FiniteDifferenceColumn(inputState, outputState, stepCount, col, h, coarse, coarseStencil) Then
        If P2FiniteDifferenceColumn(inputState, outputState, stepCount, col, h * 0.5, fine, fineStencil) Then
          derivativeScale = 0#: derivativeGap = 0#
          For row = 0 To 2
            If Abs(coarse(row)) > derivativeScale Then derivativeScale = Abs(coarse(row))
            If Abs(fine(row)) > derivativeScale Then derivativeScale = Abs(fine(row))
            If Abs(coarse(row) - fine(row)) > derivativeGap Then derivativeGap = Abs(coarse(row) - fine(row))
          Next row
          If derivativeScale < 0.00000001 * elasticScale Then derivativeScale = 0.00000001 * elasticScale
          If coarseStencil = fineStencil And derivativeGap <= 0.0001 * derivativeScale Then columnOK = True: Exit For
        End If
      End If
      h = h * 0.25
    Next attempt
    If Not columnOK Then Exit Function
    For row = 0 To 2: trialTangent(row, col) = fine(row): Next row
  Next col
  ' Commit all columns together. The stress/plastic state stays unchanged.
  For row = 0 To 2
    For col = 0 To 2: outputState.tangent(row, col) = trialTangent(row, col): Next col
  Next row
  P2FillFiniteDifferenceTangent = True
End Function

Private Function P2MaterialPointUpdateUnscaled(ByRef inputState As P2_MaterialPointInput, ByRef outputState As P2_MaterialPointOutput, Optional ByVal allowAssociatedElasticCorrection As Boolean = False, Optional ByVal linearElastic As Boolean = False)
  Dim stepInput As P2_MaterialPointInput, stepOutput As P2_MaterialPointOutput, failureOutput As P2_MaterialPointOutput
  Dim currentSx As Double, currentSy As Double, currentSz As Double, currentTxy As Double
  Dim totalPlastic(0 To 3) As Double, totalLambda As Double
  Dim stepId As Long, stepCount As Long, maxSubsteps As Long
  Dim totalIterations As Long, yieldedAny As Boolean, allOK As Boolean
  Dim specialFailureCode As Long, specialFailureMessage As String
  Dim d00 As Double, d01 As Double, d22 As Double, lameLambda As Double, shearModulus As Double
  Dim yieldValue As Double, sigmaMax As Double, sigmaMid As Double, sigmaMin As Double, angle As Double, radius As Double
  Dim sinPhi As Double, cosPhi As Double, yieldScale As Double
  Dim maximumMode As Long, minimumMode As Long, piValue As Double
  P2ResetOutput outputState
  AccelMaterialCalls = AccelMaterialCalls + 1
  P2MaterialPointUpdateUnscaled = False
  If Not P2ValidateInput(inputState, outputState) Then Exit Function
  maxSubsteps = inputState.maxSubsteps
  If maxSubsteps <= 0 Then maxSubsteps = 1
  If maxSubsteps > P2_DEFAULT_MAX_SUBSTEPS Then maxSubsteps = P2_DEFAULT_MAX_SUBSTEPS
  If Not inputState.EnableSubstepping Then maxSubsteps = 1
  piValue = 3.14159265358979
  If inputState.UseCachedConstants Then
    d00 = inputState.CachedElasticD00
    d01 = inputState.CachedElasticD01
    d22 = inputState.CachedElasticD22
    sinPhi = inputState.CachedSinFriction
    cosPhi = inputState.CachedCosFriction
  Else
    shearModulus = inputState.young / (2# * (1# + inputState.Poisson))
    lameLambda = inputState.young * inputState.Poisson / ((1# + inputState.Poisson) * (1# - 2# * inputState.Poisson))
    d00 = lameLambda + 2# * shearModulus
    d01 = lameLambda
    d22 = shearModulus
    sinPhi = Sin(inputState.frictionAngle * piValue / 180#)
    cosPhi = Cos(inputState.frictionAngle * piValue / 180#)
  End If
  outputState.TrialStress(0) = inputState.PreviousStress(0) + d00 * inputState.StrainIncrement(0) + d01 * inputState.StrainIncrement(1)
  outputState.TrialStress(1) = inputState.PreviousStress(1) + d01 * inputState.StrainIncrement(0) + d00 * inputState.StrainIncrement(1)
  outputState.TrialStress(2) = inputState.PreviousStress(2) + d22 * inputState.StrainIncrement(2)
  outputState.TrialStress(3) = inputState.PreviousStress(3) + d01 * (inputState.StrainIncrement(0) + inputState.StrainIncrement(1))
  If Not P2EvaluateYield(outputState.TrialStress(0), outputState.TrialStress(1), outputState.TrialStress(3), outputState.TrialStress(2), sinPhi, inputState.cohesion, cosPhi, yieldValue, sigmaMax, sigmaMid, sigmaMin, angle, radius, maximumMode, minimumMode) Then
    P2SetFailure outputState, P2_FAILURE_NONFINITE, "全増分の平面ひずみ弾性試行応力が有限ではありません。"
    Exit Function
  End If
  outputState.TrialYieldFunction = yieldValue
  yieldScale = Abs(sigmaMax) + Abs(sigmaMin) + 2# * inputState.cohesion * cosPhi
  If yieldScale < 1# Then yieldScale = 1#
  If linearElastic Or yieldValue <= inputState.tolerance * yieldScale Then
    outputState.Stress(0) = outputState.TrialStress(0)
    outputState.Stress(1) = outputState.TrialStress(1)
    outputState.Stress(2) = outputState.TrialStress(2)
    outputState.Stress(3) = outputState.TrialStress(3)
    outputState.tangent(0, 0) = d00: outputState.tangent(0, 1) = d01: outputState.tangent(0, 2) = 0#
    outputState.tangent(1, 0) = d01: outputState.tangent(1, 1) = d00: outputState.tangent(1, 2) = 0#
    outputState.tangent(2, 0) = 0#: outputState.tangent(2, 1) = 0#: outputState.tangent(2, 2) = d22
    outputState.PrincipalStress(0) = sigmaMax
    outputState.PrincipalStress(1) = sigmaMid
    outputState.PrincipalStress(2) = sigmaMin
    outputState.principalAngle = angle * 180# / piValue
    outputState.YieldFunction = yieldValue
    If linearElastic Then outputState.YieldFunction = 0#: outputState.TrialYieldFunction = 0#
    outputState.yielded = False
    outputState.PlasticOccurred = False
    outputState.Elastic = True
    outputState.converged = True
    outputState.iterations = 1
    outputState.UsedSubsteps = 1
    AccelNoteSubsteps 1
    P3ElasticFastCount = P3ElasticFastCount + 1
    P2MaterialPointUpdateUnscaled = True
    Exit Function
  End If
  stepCount = 1
  If inputState.PreferredSubsteps > 1 Then
    stepCount = inputState.PreferredSubsteps
    If stepCount > maxSubsteps Then stepCount = maxSubsteps
  End If
RetryMaterialDerivative:
  Do
    currentSx = inputState.PreviousStress(0)
    currentSy = inputState.PreviousStress(1)
    currentTxy = inputState.PreviousStress(2)
    currentSz = inputState.PreviousStress(3)
    totalPlastic(0) = 0#: totalPlastic(1) = 0#: totalPlastic(2) = 0#: totalPlastic(3) = 0#
    totalLambda = 0#
    totalIterations = 0
    yieldedAny = False
    specialFailureCode = 0
    specialFailureMessage = vbNullString
    allOK = True
    For stepId = 1 To stepCount
      stepInput.young = inputState.young
      stepInput.Poisson = inputState.Poisson
      stepInput.frictionAngle = inputState.frictionAngle
      stepInput.cohesion = inputState.cohesion
      stepInput.dilationAngle = inputState.dilationAngle
      stepInput.CohesionlessTensionApex = inputState.CohesionlessTensionApex
      stepInput.tolerance = inputState.tolerance
      stepInput.maxIterations = inputState.maxIterations
      stepInput.maxSubsteps = 1
      stepInput.EnableSubstepping = False
      stepInput.UseCachedConstants = inputState.UseCachedConstants
      stepInput.CachedElasticD00 = inputState.CachedElasticD00
      stepInput.CachedElasticD01 = inputState.CachedElasticD01
      stepInput.CachedElasticD22 = inputState.CachedElasticD22
      stepInput.CachedSinFriction = inputState.CachedSinFriction
      stepInput.CachedCosFriction = inputState.CachedCosFriction
      stepInput.CachedSinDilation = inputState.CachedSinDilation
      stepInput.CachedCosDilation = inputState.CachedCosDilation
      stepInput.PreviousStress(0) = currentSx
      stepInput.PreviousStress(1) = currentSy
      stepInput.PreviousStress(2) = currentTxy
      stepInput.PreviousStress(3) = currentSz
      stepInput.StrainIncrement(0) = inputState.StrainIncrement(0) / stepCount
      stepInput.StrainIncrement(1) = inputState.StrainIncrement(1) / stepCount
      stepInput.StrainIncrement(2) = inputState.StrainIncrement(2) / stepCount
      P2ResetOutput stepOutput
      If Not P2MaterialPointUpdateCore(stepInput, stepOutput) Then
        P2CopyOutput stepOutput, failureOutput
        allOK = False
        Exit For
      End If
      currentSx = stepOutput.Stress(0)
      currentSy = stepOutput.Stress(1)
      currentTxy = stepOutput.Stress(2)
      currentSz = stepOutput.Stress(3)
      totalPlastic(0) = totalPlastic(0) + stepOutput.PlasticStrain(0)
      totalPlastic(1) = totalPlastic(1) + stepOutput.PlasticStrain(1)
      totalPlastic(2) = totalPlastic(2) + stepOutput.PlasticStrain(2)
      totalPlastic(3) = totalPlastic(3) + stepOutput.PlasticStrain(3)
      totalLambda = totalLambda + stepOutput.PlasticMultiplier
      totalIterations = totalIterations + stepOutput.iterations
      If stepOutput.yielded Then yieldedAny = True
      If stepOutput.failureCode <> 0 Or Len(stepOutput.failureMessage) > 0 Then
        specialFailureCode = stepOutput.failureCode
        specialFailureMessage = stepOutput.failureMessage
      End If
    Next stepId
    If allOK Then Exit Do
    If stepCount >= maxSubsteps Then
      P2CopyOutput failureOutput, outputState
      outputState.converged = False
      P2MaterialPointUpdateUnscaled = False
      Exit Function
    End If
    stepCount = stepCount * 2
    If stepCount > maxSubsteps Then stepCount = maxSubsteps
  Loop
  outputState.Stress(0) = currentSx
  outputState.Stress(1) = currentSy
  outputState.Stress(2) = currentTxy
  outputState.Stress(3) = currentSz
  outputState.PlasticStrain(0) = totalPlastic(0)
  outputState.PlasticStrain(1) = totalPlastic(1)
  outputState.PlasticStrain(2) = totalPlastic(2)
  outputState.PlasticStrain(3) = totalPlastic(3)
  outputState.PlasticMultiplier = totalLambda
  outputState.yielded = stepOutput.yielded
  outputState.PlasticOccurred = yieldedAny
  outputState.Elastic = Not stepOutput.yielded
  outputState.converged = True
  outputState.failureCode = specialFailureCode
  outputState.failureMessage = specialFailureMessage
  outputState.iterations = totalIterations
  outputState.UsedSubsteps = stepCount
  outputState.AlgorithmicTangentReady = (stepCount = 1 And stepOutput.AlgorithmicTangentReady)
  outputState.tangent(0, 0) = stepOutput.tangent(0, 0)
  outputState.tangent(0, 1) = stepOutput.tangent(0, 1)
  outputState.tangent(0, 2) = stepOutput.tangent(0, 2)
  outputState.tangent(1, 0) = stepOutput.tangent(1, 0)
  outputState.tangent(1, 1) = stepOutput.tangent(1, 1)
  outputState.tangent(1, 2) = stepOutput.tangent(1, 2)
  outputState.tangent(2, 0) = stepOutput.tangent(2, 0)
  outputState.tangent(2, 1) = stepOutput.tangent(2, 1)
  outputState.tangent(2, 2) = stepOutput.tangent(2, 2)
  outputState.PrincipalStress(0) = stepOutput.PrincipalStress(0)
  outputState.PrincipalStress(1) = stepOutput.PrincipalStress(1)
  outputState.PrincipalStress(2) = stepOutput.PrincipalStress(2)
  outputState.principalAngle = stepOutput.principalAngle
  outputState.YieldFunction = stepOutput.YieldFunction
  ' Differentiate the complete stress update, including every substep and
  ' principal-direction change. A failed column never leaves a mixed matrix.
  If yieldedAny And Not (stepCount = 1 And stepOutput.AlgorithmicTangentReady) Then
    If Not P2FillFiniteDifferenceTangent(inputState, outputState, stepCount) Then
      ' A successful stress return can lie too close to a return-region
      ' transition for its derivative probes. Refine the COMPLETE integration
      ' before rejecting it; every retry restarts from PreviousStress and
      ' clears accumulated plastic strain/multiplier in the loop above.
      ' The same substep budget and original force/flow checks still apply.
      If stepCount < maxSubsteps Then
        stepCount = stepCount * 2
        If stepCount > maxSubsteps Then stepCount = maxSubsteps
        GoTo RetryMaterialDerivative
      End If
      ' All stress substeps have already passed the ORIGINAL constitutive
      ' checks. Failure to differentiate that map is not failure of its stress.
      ' Only an explicitly opted-in associated solver may use an elastic
      ' modified-Newton correction. Never accept a failed stress return here.
      If allowAssociatedElasticCorrection And Abs(inputState.frictionAngle - inputState.dilationAngle) <= 0.000000000001 Then
        outputState.tangent(0, 0) = d00: outputState.tangent(0, 1) = d01: outputState.tangent(0, 2) = 0#
        outputState.tangent(1, 0) = d01: outputState.tangent(1, 1) = d00: outputState.tangent(1, 2) = 0#
        outputState.tangent(2, 0) = 0#: outputState.tangent(2, 1) = 0#: outputState.tangent(2, 2) = d22
        outputState.TangentCorrectionOnly = True
        outputState.AlgorithmicTangentReady = False
      Else
        P2SetFailure outputState, P2_FAILURE_NOT_CONVERGED, "材料更新と整合する接線を評価できませんでした。"
        Exit Function
      End If
    End If
  End If
  If Not yieldedAny Then
    outputState.tangent(0, 0) = d00: outputState.tangent(0, 1) = d01: outputState.tangent(0, 2) = 0#
    outputState.tangent(1, 0) = d01: outputState.tangent(1, 1) = d00: outputState.tangent(1, 2) = 0#
    outputState.tangent(2, 0) = 0#: outputState.tangent(2, 1) = 0#: outputState.tangent(2, 2) = d22
    outputState.PrincipalStress(0) = sigmaMax
    outputState.PrincipalStress(1) = sigmaMid
    outputState.PrincipalStress(2) = sigmaMin
    outputState.principalAngle = angle * 180# / piValue
    outputState.YieldFunction = yieldValue
  End If
  ' Count the accepted integration once, after derivative retries/rejection.
  AccelNoteSubsteps stepCount
  P2MaterialPointUpdateUnscaled = True
End Function

Public Function P2IsPlasticState(ByRef outputState As P2_MaterialPointOutput) As Boolean
  P2IsPlasticState = outputState.yielded
End Function

Private Sub P2SetSelfTestInput(ByRef inputState As P2_MaterialPointInput, ByVal ex As Double, ByVal ey As Double, ByVal gammaXY As Double, ByVal phi As Double, ByVal cohesionValue As Double, ByVal psi As Double)
  Dim i As Long
  inputState.young = 1000#
  inputState.Poisson = 0.3
  inputState.frictionAngle = phi
  inputState.cohesion = cohesionValue
  inputState.dilationAngle = psi
  inputState.tolerance = 0.00000001
  inputState.maxIterations = P2_DEFAULT_MAX_ITERATIONS
  inputState.maxSubsteps = P2_DEFAULT_MAX_SUBSTEPS
  inputState.EnableSubstepping = True
  For i = 0 To 3
    inputState.PreviousStress(i) = 0#
  Next i
  inputState.StrainIncrement(0) = ex
  inputState.StrainIncrement(1) = ey
  inputState.StrainIncrement(2) = gammaXY
End Sub

Private Function P2RunSelfTestCase(ByRef ws As Worksheet, ByVal rowNumber As Long, ByVal startColumn As Long, ByVal caseName As String, ByRef inputState As P2_MaterialPointInput, ByVal expectedYielded As Boolean, ByVal expectedFailureCode As Long, ByRef outputState As P2_MaterialPointOutput) As Boolean
  Dim passed As Boolean, yieldScale As Double
  passed = P2MaterialPointUpdate(inputState, outputState)
  If expectedFailureCode = P2_FAILURE_NOT_CONVERGED Then
    passed = (Not passed) And (Not outputState.converged) And outputState.failureCode = expectedFailureCode
    GoTo WriteSelfTestResult
  End If
  If passed Then
    If Not outputState.converged Then passed = False
  End If
  If passed Then
    If outputState.yielded <> expectedYielded Then passed = False
  End If
  If passed Then
    If expectedFailureCode <> 0 Then
      If outputState.failureCode <> expectedFailureCode Then passed = False
    End If
  End If
  If passed Then
    yieldScale = Abs(outputState.PrincipalStress(0)) + Abs(outputState.PrincipalStress(2)) + 2# * inputState.cohesion
    If yieldScale < 1# Then yieldScale = 1#
    If outputState.yielded Then
      If Abs(outputState.YieldFunction) > 0.000001 * yieldScale Then passed = False
    End If
  End If
WriteSelfTestResult:
  ws.cells(rowNumber, startColumn).value2 = caseName
  ws.cells(rowNumber, startColumn + 1).value2 = outputState.converged
  ws.cells(rowNumber, startColumn + 2).value2 = outputState.yielded
  ws.cells(rowNumber, startColumn + 3).value2 = outputState.Elastic
  ws.cells(rowNumber, startColumn + 4).value2 = outputState.TrialYieldFunction
  ws.cells(rowNumber, startColumn + 5).value2 = outputState.YieldFunction
  ws.cells(rowNumber, startColumn + 6).value2 = outputState.PlasticMultiplier
  ws.cells(rowNumber, startColumn + 7).value2 = outputState.failureCode
  ws.cells(rowNumber, startColumn + 9).value2 = outputState.Stress(3)
  ws.cells(rowNumber, startColumn + 10).value2 = outputState.PlasticStrain(3)
  If passed Then
    ws.cells(rowNumber, startColumn + 8).value2 = "PASS"
  Else
    ws.cells(rowNumber, startColumn + 8).value2 = "FAIL"
  End If
  P2RunSelfTestCase = passed
End Function

Public Function P2RunMaterialPointSelfTest() As Boolean
  Dim ws As Worksheet, inputState As P2_MaterialPointInput, outputState As P2_MaterialPointOutput
  Dim plasticOutput As P2_MaterialPointOutput, rotationOutput As P2_MaterialPointOutput
  Dim rowNumber As Long, allPassed As Boolean, passed As Boolean, testStartColumn As Long
  Dim principalDifference As Double, tangentDifference As Double
  On Error GoTo Failed
  Set ws = GetIntegratedResultSheet()
  testStartColumn = FEM_INTEGRATED_P2_TEST_START_COLUMN
  ws.range(ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW, testStartColumn), ws.cells(FEM_INTEGRATED_P2_TEST_END_ROW, testStartColumn + 11)).ClearContents
  ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW, testStartColumn).value2 = "P2 Material Point Self Test"
  ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW + 1, testStartColumn).value2 = "Case"
  ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW + 1, testStartColumn + 1).value2 = "Converged"
  ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW + 1, testStartColumn + 2).value2 = "Yielded"
  ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW + 1, testStartColumn + 3).value2 = "Elastic"
  ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW + 1, testStartColumn + 4).value2 = "TrialF"
  ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW + 1, testStartColumn + 5).value2 = "FinalF"
  ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW + 1, testStartColumn + 6).value2 = "PlasticMultiplier"
  ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW + 1, testStartColumn + 7).value2 = "FailureCode"
  ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW + 1, testStartColumn + 8).value2 = "Status"
  ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW + 1, testStartColumn + 9).value2 = "SigmaZ"
  ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW + 1, testStartColumn + 10).value2 = "PlasticStrainZ"
  rowNumber = FEM_INTEGRATED_P2_TEST_START_ROW + 2
  allPassed = True

  P2SetSelfTestInput inputState, 0.0001, 0#, 0#, 30#, 100#, 0#
  passed = P2RunSelfTestCase(ws, rowNumber, testStartColumn, "elastic", inputState, False, 0, outputState): If Not passed Then allPassed = False
  rowNumber = rowNumber + 1
  P2SetSelfTestInput inputState, 0#, 0#, 0#, 30#, 1#, 0#
  passed = P2RunSelfTestCase(ws, rowNumber, testStartColumn, "zero_stress", inputState, False, 0, outputState): If Not passed Then allPassed = False
  rowNumber = rowNumber + 1
  P2SetSelfTestInput inputState, 0.005, 0.005, 0#, 30#, 1#, 0#
  passed = P2RunSelfTestCase(ws, rowNumber, testStartColumn, "equal_principal_stress", inputState, False, 0, outputState): If Not passed Then allPassed = False
  rowNumber = rowNumber + 1
  P2SetSelfTestInput inputState, 0.0001, 0.0002, 0#, 30#, 100#, 0#
  passed = P2RunSelfTestCase(ws, rowNumber, testStartColumn, "plane_strain_sigma_z", inputState, False, 0, outputState)
  If Abs(outputState.Stress(3) - inputState.young * inputState.Poisson / ((1# + inputState.Poisson) * (1# - 2# * inputState.Poisson)) * 0.0003) > 0.00000001 Then passed = False
  If Abs(outputState.PlasticStrain(3)) > 0.000000000001 Then passed = False
  If Not passed Then allPassed = False
  rowNumber = rowNumber + 1
  P2SetSelfTestInput inputState, 0.01, -0.009, 0#, 30#, 1#, 0#
  passed = P2RunSelfTestCase(ws, rowNumber, testStartColumn, "plastic_loading_psi0", inputState, True, 0, plasticOutput): If Not passed Then allPassed = False
  rowNumber = rowNumber + 1
  inputState.PreviousStress(0) = plasticOutput.Stress(0)
  inputState.PreviousStress(1) = plasticOutput.Stress(1)
  inputState.PreviousStress(2) = plasticOutput.Stress(2)
  inputState.PreviousStress(3) = plasticOutput.Stress(3)
  inputState.StrainIncrement(0) = 0.0005
  inputState.StrainIncrement(1) = 0.0005
  inputState.StrainIncrement(2) = 0#
  passed = P2RunSelfTestCase(ws, rowNumber, testStartColumn, "unloading", inputState, False, 0, outputState): If Not passed Then allPassed = False
  rowNumber = rowNumber + 1
  P2SetSelfTestInput inputState, 0.01, -0.009, 0#, 30#, 0#, 0#
  passed = P2RunSelfTestCase(ws, rowNumber, testStartColumn, "zero_cohesion", inputState, True, 0, outputState): If Not passed Then allPassed = False
  rowNumber = rowNumber + 1
  P2SetSelfTestInput inputState, 0#, 0#, 0.02, 0#, 5#, 0#
  passed = P2RunSelfTestCase(ws, rowNumber, testStartColumn, "zero_friction", inputState, True, 0, outputState): If Not passed Then allPassed = False
  rowNumber = rowNumber + 1
  P2SetSelfTestInput inputState, -0.002, 0#, 0#, 30#, 1#, 30#
  passed = P2RunSelfTestCase(ws, rowNumber, testStartColumn, "associated_flow_psi_phi", inputState, True, 0, outputState): If Not passed Then allPassed = False
  rowNumber = rowNumber + 1
  P2SetSelfTestInput inputState, -0.002, 0#, 0#, 30#, 1#, 0#
  passed = P2RunSelfTestCase(ws, rowNumber, testStartColumn, "nonassociated_flow_psi0", inputState, True, 0, outputState): If Not passed Then allPassed = False
  rowNumber = rowNumber + 1
  P2SetSelfTestInput inputState, -0.002, 0#, 0#, 30#, 1#, 0#
  passed = P2RunSelfTestCase(ws, rowNumber, testStartColumn, "rotation_reference_x", inputState, True, 0, outputState): If Not passed Then allPassed = False
  P2SetSelfTestInput inputState, 0#, -0.002, 0#, 30#, 1#, 0#
  passed = P2RunSelfTestCase(ws, rowNumber + 1, testStartColumn, "rotation_reference_y", inputState, True, 0, rotationOutput): If Not passed Then allPassed = False
  principalDifference = Abs(outputState.PrincipalStress(0) - rotationOutput.PrincipalStress(0)) + Abs(outputState.PrincipalStress(1) - rotationOutput.PrincipalStress(1))
  If principalDifference > 0.000001 Then allPassed = False
  rowNumber = rowNumber + 2
  P2SetSelfTestInput inputState, 0#, 0#, 0#, 30#, 0#, 30#
  inputState.PreviousStress(0) = -10#: inputState.PreviousStress(1) = -10#: inputState.PreviousStress(2) = 0#: inputState.PreviousStress(3) = -10#
  passed = P2RunSelfTestCase(ws, rowNumber, testStartColumn, "mohr_coulomb_vertex_3d", inputState, True, P2_FAILURE_VERTEX, outputState): If Not passed Then allPassed = False
  rowNumber = rowNumber + 1
  ' Zero-dilatancy cannot return a strongly tensile mean stress to the MC apex.
  ' These are expected rejection tests, not admissible plastic loading examples.
  P2SetSelfTestInput inputState, -0.1, 0#, 0#, 30#, 1#, 0#
  passed = P2RunSelfTestCase(ws, rowNumber, testStartColumn, "tensile_mean_psi0_rejected", inputState, True, P2_FAILURE_NOT_CONVERGED, outputState): If Not passed Then allPassed = False
  rowNumber = rowNumber + 1
  P2SetSelfTestInput inputState, -0.05, 0#, 0#, 30#, 0#, 0#
  passed = P2RunSelfTestCase(ws, rowNumber, testStartColumn, "tensile_zero_cohesion_rejected", inputState, True, P2_FAILURE_NOT_CONVERGED, outputState): If Not passed Then allPassed = False
  rowNumber = rowNumber + 1
  ws.cells(rowNumber, testStartColumn).value2 = "rotation_principal_difference"
  ws.cells(rowNumber, testStartColumn + 1).value2 = principalDifference
  rowNumber = rowNumber + 1
  tangentDifference = Abs(plasticOutput.tangent(0, 1) - plasticOutput.tangent(1, 0))
  ws.cells(rowNumber, testStartColumn).value2 = "nonassociated_tangent_asymmetry"
  ws.cells(rowNumber, testStartColumn + 1).value2 = tangentDifference
  ws.cells(rowNumber + 1, testStartColumn).value2 = "Overall"
  If allPassed Then
    ws.cells(rowNumber + 1, testStartColumn + 1).value2 = "PASS"
  Else
    ws.cells(rowNumber + 1, testStartColumn + 1).value2 = "FAIL"
  End If
  ws.range(ws.columns(testStartColumn), ws.columns(testStartColumn + 10)).EntireColumn.AutoFit
  P2RunMaterialPointSelfTest = allPassed
  Exit Function
Failed:
  If Not ws Is Nothing Then
    ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW, testStartColumn + 9).value2 = "ERROR"
    ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW, testStartColumn + 10).value2 = Err.number
    ws.cells(FEM_INTEGRATED_P2_TEST_START_ROW, testStartColumn + 11).value2 = Err.description
  End If
  P2RunMaterialPointSelfTest = False
End Function

Public Function P2RunEdgeReturnSelfTest() As Boolean
  Dim inputState As P2_MaterialPointInput, outputState As P2_MaterialPointOutput
  Dim exValues(0 To 6) As Double, eyValues(0 To 6) As Double, gammaValues(0 To 4) As Double
  Dim i As Long, j As Long, k As Long
  On Error GoTo Failed
  exValues(0) = -0.02: exValues(1) = -0.01: exValues(2) = -0.005: exValues(3) = -0.002: exValues(4) = 0.002: exValues(5) = 0.005: exValues(6) = 0.01
  eyValues(0) = -0.02: eyValues(1) = -0.01: eyValues(2) = -0.005: eyValues(3) = -0.002: eyValues(4) = 0.002: eyValues(5) = 0.005: eyValues(6) = 0.01
  gammaValues(0) = -0.01: gammaValues(1) = -0.002: gammaValues(2) = 0#: gammaValues(3) = 0.002: gammaValues(4) = 0.01
  P2SetSelfTestInput inputState, -0.1, 0.098, -0.1, 30#, 1#, 0#
  If P2MaterialPointUpdate(inputState, outputState) Then
    If outputState.yielded And outputState.converged And outputState.failureCode <> P2_FAILURE_VERTEX And Abs(outputState.PrincipalStress(0) - outputState.PrincipalStress(1)) <= 0.000001 And Abs(outputState.PrincipalStress(1) - outputState.PrincipalStress(2)) > 0.0001 Then
      P2RunEdgeReturnSelfTest = True
      Exit Function
    End If
  End If
  P2SetSelfTestInput inputState, -0.1, 0.098, 0#, 30#, 1#, 0#
  If P2MaterialPointUpdate(inputState, outputState) Then
    If outputState.yielded And outputState.converged And outputState.failureCode <> P2_FAILURE_VERTEX And Abs(outputState.PrincipalStress(0) - outputState.PrincipalStress(1)) <= 0.000001 And Abs(outputState.PrincipalStress(1) - outputState.PrincipalStress(2)) > 0.0001 Then
      P2RunEdgeReturnSelfTest = True
      Exit Function
    End If
  End If
  For i = 0 To 6
    For j = 0 To 6
      For k = 0 To 4
        P2SetSelfTestInput inputState, exValues(i), eyValues(j), gammaValues(k), 30#, 1#, 0#
        If P2MaterialPointUpdate(inputState, outputState) Then
          If outputState.yielded And outputState.converged And outputState.failureCode <> P2_FAILURE_VERTEX And Abs(outputState.PrincipalStress(0) - outputState.PrincipalStress(1)) <= 0.000001 And Abs(outputState.PrincipalStress(1) - outputState.PrincipalStress(2)) > 0.0001 Then
            P2RunEdgeReturnSelfTest = True
            Exit Function
          End If
        End If
      Next k
    Next j
  Next i
  P2RunEdgeReturnSelfTest = False
  Exit Function
Failed:
  P2RunEdgeReturnSelfTest = False
End Function

Public Function P2RunEdgeReturnCaseReport() As String
  Dim inputState As P2_MaterialPointInput, outputState As P2_MaterialPointOutput
  On Error GoTo Failed
  P2SetSelfTestInput inputState, -0.1, 0.098, -0.1, 30#, 1#, 0#
  If P2MaterialPointUpdate(inputState, outputState) Then
    P2RunEdgeReturnCaseReport = "ok=True|message=" & outputState.failureMessage & "|failure=" & CStr(outputState.failureCode) & "|yield=" & CStr(outputState.YieldFunction) & "|s0=" & CStr(outputState.PrincipalStress(0)) & "|s1=" & CStr(outputState.PrincipalStress(1)) & "|s2=" & CStr(outputState.PrincipalStress(2))
  Else
    P2RunEdgeReturnCaseReport = "ok=False|message=" & outputState.failureMessage & "|failure=" & CStr(outputState.failureCode) & "|yield=" & CStr(outputState.YieldFunction) & "|s0=" & CStr(outputState.PrincipalStress(0)) & "|s1=" & CStr(outputState.PrincipalStress(1)) & "|s2=" & CStr(outputState.PrincipalStress(2))
  End If
  Exit Function
Failed:
  P2RunEdgeReturnCaseReport = "error=" & CStr(Err.number) & "|" & Err.description
End Function



Private Sub P3ApplyIncrementPredictor(ByVal deltaLambda As Double, ByVal prescribedFactor As Double, ByRef used As Boolean)
  Dim i As Long, ratio As Double
  used = False
  If Not AccelV1 Or AccelBaselineRetry Or Not AccelHistoryReady Then Exit Sub
  If Not AdaptiveAllowMethod(1) Then Exit Sub
  If P3AfterCutback Or AccelPreviousStep <= 0# Or P6MixedUP Or P3HasJointElements Then Exit Sub
  ratio = deltaLambda / AccelPreviousStep
  If ratio <= 0# Or ratio > AccelPredictMaxRatio Then Exit Sub
  ratio = ratio * AccelPredictBeta
  If ratio <= 0# Then Exit Sub
  For i = 0 To lastDof
    If NodeCond(i) = 0 Then
      TDisp(i) = P3CommittedDisp(i) + ratio * AccelDelta(i)
    Else
      TDisp(i) = P3TargetBoundaryDisp(i, prescribedFactor)
    End If
    UDisp(i) = TDisp(i)
  Next i
  P3TrialStateValid = False
  used = True
  AccelPredictCount = AccelPredictCount + 1
  AdaptiveUseMethod 1
End Sub

Private Sub P3AccelResetAA()
  mAAReady = False
End Sub

Private Function P3AccelTryAA(ByRef incrementBase() As Double, ByRef targetForce() As Double, ByRef internalForce() As Double, ByRef correctionRatio As Double, ByVal residualBefore As Double) As Boolean
  Dim x0() As Double, f0() As Double, candidate() As Double
  Dim i As Long, num As Double, den As Double, corrScale As Double, d As Double, gamma As Double
  Dim plainRes As Double, candidateRes As Double, valid As Boolean, adaptiveStart As Double, adaptiveRejectReason As String
  P3AccelTryAA = False
  If Not AccelV4 Or AccelBaselineRetry Or P6MixedUP Or P3HasJointElements Then
    mAAReady = False: Exit Function
  End If
  If P3TangentAge = 0 Or P3TangentJustRebuilt Or P3ForceTangentRebuild Or P3Ls50Pending Or P3Ls50Watch Or P3AfterCutback Then
    mAAReady = False: Exit Function
  End If
  If Not AdaptiveAllowAA(RelativeResidualFree, P3_ENGINEERING_RESIDUAL) Then mAAReady = False: Exit Function
  If Not AccelSmallTangentChange() Then mAAReady = False: Exit Function
  x0 = TDisp: f0 = Disp
  If mAAReady Then
    If mAAFactor <> P6FactorizationCount Then mAAReady = False
  End If
  If mAAReady Then
    For i = 0 To lastDof
      If NodeCond(i) = 0 Then
        d = f0(i) - mAAF(i)
        num = num + d * f0(i): den = den + d * d: corrScale = corrScale + f0(i) * f0(i)
      End If
    Next i
    If den <= 1E-24 * (corrScale + 1E-30) Then mAAReady = False
  End If
  If Not mAAReady Then
    ' Seed only from the existing, undamped Newton/line-search path.
    mAAX = x0: mAAF = f0: mAAFactor = P6FactorizationCount
    mAAReady = True
    Exit Function
  End If
  If AdaptiveEnabled Then adaptiveStart = Timer
  AdaptiveUseMethod 4
  plainRes = 1E+30: candidateRes = 1E+30
  gamma = num / den
  If Not P2IsFinite(gamma) Or Abs(gamma) > 1# Then adaptiveRejectReason = "MIXING_LIMIT": GoTo RejectAA
  ReDim candidate(lastDof)
  For i = 0 To lastDof
    candidate(i) = x0(i) + f0(i)
    If NodeCond(i) = 0 Then candidate(i) = candidate(i) - gamma * ((x0(i) - mAAX(i)) + (f0(i) - mAAF(i)))
    If Not P2IsFinite(candidate(i)) Then adaptiveRejectReason = "NONFINITE": GoTo RejectAA
    TDisp(i) = x0(i) + f0(i): UDisp(i) = TDisp(i)
  Next i
  P3TrialStateValid = False
  If Not P3EvaluateTrialState(incrementBase, internalForce) Then adaptiveRejectReason = "PLAIN_MATERIAL": GoTo RejectAA
  P3UpdateResidualNormOnly targetForce, internalForce
  plainRes = ResidualNormFree
  P3RestoreCommittedMaterialState False
  For i = 0 To lastDof: TDisp(i) = candidate(i): UDisp(i) = candidate(i): Next i
  If Not P3EvaluateTrialState(incrementBase, internalForce) Then adaptiveRejectReason = "CANDIDATE_MATERIAL": GoTo RejectAA
  P3UpdateResidualMetrics targetForce, internalForce
  candidateRes = ResidualNormFree
  If candidateRes >= plainRes Or candidateRes >= residualBefore * 0.9999 Then adaptiveRejectReason = "NO_RESIDUAL_GAIN": GoTo RejectAA
  If P3FactorPlasticXorCount() <> 0 Then adaptiveRejectReason = "ACTIVE_SET": GoTo RejectAA
  If Not AccelSmallTangentChange() Then adaptiveRejectReason = "TANGENT_OR_BRANCH": GoTo RejectAA
  For i = 0 To lastDof: Disp(i) = candidate(i) - x0(i): Next i
  P3ApplyCorrectionRatioFromDir 1#, x0, correctionRatio
  P6LsNoteAccept 1#, False
  P6LsNoteQ residualBefore, ResidualNormFree
  mAAX = x0: mAAF = f0: mAAFactor = P6FactorizationCount
  AccelAACount = AccelAACount + 1
  If AdaptiveEnabled Then AdaptiveNoteAA plainRes, candidateRes, P6ElapsedMs(adaptiveStart), True, "RESIDUAL_GAIN"
  If AccelTrace Then P6SolverEvent "ANDERSON_ACCEPT", "gamma=" & Format$(gamma, "0.000") & ";plain=" & Format$(plainRes, "0.000E+00") & ";candidate=" & Format$(candidateRes, "0.000E+00")
  P3AccelTryAA = True
  Exit Function
RejectAA:
  If AdaptiveEnabled Then AdaptiveNoteAA plainRes, candidateRes, P6ElapsedMs(adaptiveStart), False, adaptiveRejectReason
  AccelAAReject = AccelAAReject + 1
  mAAReady = False
  P3RestoreCommittedMaterialState False
  For i = 0 To lastDof: TDisp(i) = x0(i): UDisp(i) = x0(i): Disp(i) = f0(i): Next i
  P3TrialStateValid = False
  ' Fatal errors are handled by the outer retry/abort path; transient candidate failure is discarded.
  If Not P3IsFatalFailure() Then P3ClearTransientFailure
End Function

Private Sub P3SetGlobalBudgetFailure()
  mLineSearchFailure = "GLOBAL_ITERATION_LIMIT"
  P3LineSearchRetryCorrection = False
  SetAnalysisFailure RESULT_NONCONVERGED, "全体反復と回復補正の合計が上限に達しました。状態は前増分へ戻します。", vbObjectError + 3207, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
End Sub

Private Function P3TryNewtonWatchdog(ByRef incrementBase() As Double, ByRef targetForce() As Double, ByRef internalForce() As Double, ByRef correctionRatio As Double, ByRef localIteration As Long) As Boolean
  If P3AssociatedPotentialEligible() Then
    P3TryNewtonWatchdog = P3TryAssociatedPotentialWatchdog(incrementBase, targetForce, internalForce, correctionRatio, localIteration)
    Exit Function
  End If
  ' Bounded look-ahead crosses a nonsmooth merit ridge without committing it.
  ' Accept only if the combined correction decreases the ORIGINAL free residual.
  Dim savedT() As Double, savedDirection() As Double
  Dim i As Long, attempt As Long, innerStep As Long
  Dim alpha As Double, originalNorm As Double, oldLinearResidual As Double, oldLinearIterations As Long
  Dim errorNumber As Long, errorMessage As String, failedStatus As String, failedError As Long
  Dim failedElement As Long, failedGauss As Long, budgetExhausted As Boolean
  P3TryNewtonWatchdog = False
  If Not P3BoundaryDispSatisfied() Then Exit Function
  If P6SolverMemoryLimitBytes > 0# Then
    If P6CSRStorageBytes + CDbl(nDof) * (CDbl(3 * BandWidth + 1) * 8# + 48#) > P6SolverMemoryLimitBytes Then Exit Function
  End If
  On Error GoTo FatalTrial
  ReDim savedT(lastDof): ReDim savedDirection(lastDof)
  For i = 0 To lastDof: savedT(i) = TDisp(i): savedDirection(i) = Disp(i): Next i
  oldLinearResidual = P6IterativeLastResidual: oldLinearIterations = P6IterativeLastIterations
  If Not P3EvaluateTrialState(incrementBase, internalForce) Then GoTo FatalTrial
  P3UpdateResidualMetrics targetForce, internalForce
  originalNorm = ResidualNormFree: alpha = 1#
  For attempt = 1 To 3
    P3RestoreCommittedMaterialState False
    For i = 0 To lastDof
      TDisp(i) = savedT(i) + alpha * savedDirection(i): UDisp(i) = TDisp(i)
    Next i
    For innerStep = 1 To 6
      P6LsNoteTry
      If Not P3EvaluateTrialState(incrementBase, internalForce) Then
        If P3MaterialFailureIsFatal() Then GoTo FatalTrial
        P3ClearTransientFailure
        GoTo NextWatchdogAlpha
      End If
      P3UpdateResidualMetrics targetForce, internalForce
      If Not P2IsFinite(ResidualNormFree) Then GoTo NextWatchdogAlpha
      If ResidualNormFree <= originalNorm * (1# - 0.0001) Then
        For i = 0 To lastDof: Disp(i) = TDisp(i) - savedT(i): Next i
        P3ApplyCorrectionRatioFromDir 1#, savedT, correctionRatio
        P3LineSearchRetryCorrection = False: mLineSearchFailure = ""
        P6LsNoteAccept alpha, False: P6LsNoteQ originalNorm, ResidualNormFree
        IncrementLogLineSearchAlpha alpha
        P6SolverEvent "NEWTON_WATCHDOG_ACCEPT", "first_alpha=" & CStr(alpha) & ";steps=" & CStr(innerStep) & ";relative_residual=" & Format$(RelativeResidualFree, "0.000E+00")
        NewtonProgressRecord localIteration, RelativeResidualFree
        P3TryNewtonWatchdog = True
        Exit Function
      End If
      If innerStep = 6 Or ResidualNormFree > 100# * originalNorm Then GoTo NextWatchdogAlpha
      For i = 0 To lastDof
        Disp(i) = 0#: force(i) = 0#
        If NodeCond(i) = 0 Then force(i) = targetForce(i) - internalForce(i)
      Next i
      If localIteration >= P3GlobalIterationLimit(localIteration) Then
        budgetExhausted = True: GoTo RestoreWatchdog
      End If
      If Not P3RebuildTangentFromSpmat() Then GoTo FatalTrial
      SetBoundaryCondition
      localIteration = localIteration + 1
      P3GlobalIterationCount = P3GlobalIterationCount + 1: P6PerfNewtonCount = P6PerfNewtonCount + 1
      If Not BandSolver() Then
        If P3IsFatalFailure() Then GoTo FatalTrial
        ' Only ordinary linear nonconvergence may reject this optional candidate.
        P3ClearTransientFailure
        GoTo NextWatchdogAlpha
      End If
      For i = 0 To lastDof
        TDisp(i) = TDisp(i) + Disp(i): UDisp(i) = TDisp(i)
      Next i
    Next innerStep
NextWatchdogAlpha:
    alpha = alpha * 0.5
  Next attempt
RestoreWatchdog:
  ' Restore both state AND operator before the regularized recovery is attempted.
  P3RestoreCommittedMaterialState False
  For i = 0 To lastDof: TDisp(i) = savedT(i): UDisp(i) = savedT(i): Disp(i) = savedDirection(i): Next i
  If Not P3EvaluateTrialState(incrementBase, internalForce) Then GoTo FatalTrial
  P3UpdateResidualMetrics targetForce, internalForce
  If Not P3RebuildTangentFromSpmat() Then GoTo FatalTrial
  P6IterativeLastResidual = oldLinearResidual: P6IterativeLastIterations = oldLinearIterations
  If budgetExhausted Then P3SetGlobalBudgetFailure
  Exit Function
FatalTrial:
  errorNumber = Err.number: errorMessage = Err.description
  If errorNumber <> 0 Then
    If errorNumber = 7 Then
      SetAnalysisFailure RESULT_CAPACITY_ERROR, errorMessage, errorNumber, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
    Else
      SetAnalysisFailure RESULT_RUNTIME_ERROR, errorMessage, errorNumber, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
    End If
    Err.Clear
  End If
  failedStatus = ResultStatus: failedError = AnalysisErrorNumber: errorMessage = AnalysisMessage
  failedElement = FailureElement: failedGauss = FailureGaussPoint
  On Error Resume Next
  P3RestoreCommittedMaterialState False
  For i = 0 To lastDof: TDisp(i) = savedT(i): UDisp(i) = savedT(i): Next i
  SetAnalysisFailure failedStatus, errorMessage, failedError, failedElement, failedGauss, CurrentIncrement, CurrentIteration
  P3LineSearchRetryCorrection = False
  mLineSearchFailure = "WATCHDOG_FATAL"
End Function

Private Function P3TryResidualRecovery(ByRef incrementBase() As Double, ByRef targetForce() As Double, ByRef internalForce() As Double, ByRef correctionRatio As Double, ByRef localIteration As Long) As Boolean
  Dim i As Long, attempt As Long, damping As Double, residualBefore As Double
  P3TryResidualRecovery = False
  If Not P3BoundaryDispSatisfied() Then Exit Function
  damping = 0.00000001
  For attempt = 1 To 6
    If localIteration >= P3GlobalIterationLimit(localIteration) Then
      Call P3SetGlobalBudgetFailure
      Exit Function
    End If
    If Not P3EvaluateTrialState(incrementBase, internalForce) Then Exit Function
    P3UpdateResidualMetrics targetForce, internalForce
    residualBefore = ResidualNormFree
    For i = 0 To lastDof
      force(i) = 0#: Disp(i) = 0#
      If NodeCond(i) = 0 Then force(i) = targetForce(i) - internalForce(i)
    Next i
    localIteration = localIteration + 1
    P3GlobalIterationCount = P3GlobalIterationCount + 1: P6PerfNewtonCount = P6PerfNewtonCount + 1
    If P6SolveResidualRecovery(damping) Then
      If P3ApplyLineSearch(incrementBase, targetForce, internalForce, correctionRatio, residualBefore, 12) Then
        NewtonProgressRecord localIteration, RelativeResidualFree
        P6SolverEvent "REGULARIZED_CORRECTION_ACCEPT", "damping=" & Format$(damping, "0.000E+00") & ";relres=" & Format$(RelativeResidualFree, "0.000E+00") & ";correction=" & Format$(correctionRatio, "0.000E+00")
        P3TryResidualRecovery = True: Exit Function
      End If
    End If
    If P3IsFatalFailure() Then Exit Function
    damping = damping * 100#
  Next attempt
End Function

Private Function P3AccelApplyCorrection(ByRef incrementBase() As Double, ByRef targetForce() As Double, ByRef internalForce() As Double, ByRef correctionRatio As Double, ByVal residualBefore As Double, ByRef localIteration As Long) As Boolean
  Dim cutsBefore As Long, ok As Boolean
  ' One normal correction may spend up to 3*5 watchdog solves plus six
  ' regularized solves. Reserve that bounded work only from fresh, declining
  ' accepted residuals; intermediate potential steps cannot renew the budget.
  NewtonProgressReserveRecovery P3BaseGlobalIterationLimit(), localIteration, 21
  mAccelAttemptFailure = ""
  mLineSearchFailure = "": mLineSearchTries = 0: mLineSearchMaterialRejects = 0: mLineSearchBestQ = -1#
  cutsBefore = P3LineSearchCuts
  If Not P3IncoElasticCorrection And P6ReadSetting("ASSOCIATED_ENERGY_FIRST", 0#) = 1# Then
    If P3AssociatedPotentialEligible() Then
      If P3TryNewtonWatchdog(incrementBase, targetForce, internalForce, correctionRatio, localIteration) Then
        mAAReady = False: P3AccelApplyCorrection = True: Exit Function
      End If
      If P3IsFatalFailure() Or localIteration >= P3GlobalIterationLimit(localIteration) Then Exit Function
    End If
  End If
  If P3IncoElasticCorrection Then
    ok = P3ApplyLineSearch(incrementBase, targetForce, internalForce, correctionRatio, residualBefore, 16)
    If Not ok And Not P3IsFatalFailure() Then ok = P3TryNewtonWatchdog(incrementBase, targetForce, internalForce, correctionRatio, localIteration)
    P3AccelApplyCorrection = ok
    Exit Function
  End If
  If P3AccelTryAA(incrementBase, targetForce, internalForce, correctionRatio, residualBefore) Then
    P3AccelApplyCorrection = True: Exit Function
  End If
  If P3IsFatalFailure() Then Exit Function
  If P3FlowPolicyIsInconsistent() Then
    ok = P3ApplyLineSearch(incrementBase, targetForce, internalForce, correctionRatio, residualBefore, P3_LINESEARCH_MAX)
    If Not ok And Not P3IsFatalFailure() Then ok = P3TryNewtonWatchdog(incrementBase, targetForce, internalForce, correctionRatio, localIteration)
    If Not ok And Not P3IsFatalFailure() Then ok = P3TryResidualRecovery(incrementBase, targetForce, internalForce, correctionRatio, localIteration)
  Else
    ok = P3ApplyLineSearch(incrementBase, targetForce, internalForce, correctionRatio, residualBefore)
    If Not ok And Not P3IsFatalFailure() Then ok = P3TrySymmetricCorrection(incrementBase, targetForce, internalForce, correctionRatio, localIteration)
    If Not ok And Not P3IsFatalFailure() And P3AssociatedPotentialEligible() Then ok = P3TryNewtonWatchdog(incrementBase, targetForce, internalForce, correctionRatio, localIteration)
    If Not ok And Not P3IsFatalFailure() Then ok = P3TryResidualRecovery(incrementBase, targetForce, internalForce, correctionRatio, localIteration)
  End If
  If Not ok Or P3LineSearchCuts <> cutsBefore Then mAAReady = False
  P3AccelApplyCorrection = ok
End Function

Private Function V3ElapsedSeconds(ByVal startedAt As Double) As Double
  V3ElapsedSeconds = Timer - startedAt
  If V3ElapsedSeconds < 0# Then V3ElapsedSeconds = V3ElapsedSeconds + 86400#
End Function

Private Sub V3BeginTrialCost()
  V3TrialStartedAt = Timer
End Sub

Private Sub V3RecordTrialCost(ByVal passed As Boolean)
  Dim elapsed As Double
  elapsed = V3ElapsedSeconds(V3TrialStartedAt)
  If elapsed <= 0# Then Exit Sub
  If passed Then
    V3LastPassCostSec = elapsed
    V3PassCostSamples = V3PassCostSamples + 1
  Else
    V3LastFailCostSec = elapsed
    V3FailCostSamples = V3FailCostSamples + 1
  End If
End Sub

Public Function P3AccelFailureReason() As String
  P3AccelFailureReason = mAccelAttemptFailure
  If Len(P3AccelFailureReason) = 0 Then
    If AnalysisErrorNumber <> 0 Then
      P3AccelFailureReason = "ANALYSIS_" & ResultStatus & "_" & CStr(AnalysisErrorNumber)
    Else
      P3AccelFailureReason = "ATTEMPT_NOT_CONVERGED"
    End If
  End If
End Function

' Factor reuse must also notice a reversed friction direction / compression branch.
' Public contact output remains 0=stick,1=open,2=slip; these extra bits are internal only.
Public Function P3JointTangentState(ByVal e As Long, ByVal gp As Long) As Long
  P3JointTangentState = Elem(e).JointContact(gp)
  If P3JointTangentState = 2 And (P3FlowPolicyIsInconsistent() Or GWActive) Then
    If Elem(e).Stmat(0, gp) > 0# Then P3JointTangentState = P3JointTangentState + 4
    If Elem(e).Stmat(1, gp) < 0# Then P3JointTangentState = P3JointTangentState + 8
  End If
End Function


Private Function P3AssociatedPotentialEligible() As Boolean
  Dim m As Long, e As Long, g As Long
  If P6ReadSetting("ASSOCIATED_ENERGY_RECOVERY", 0#) = 0# Then Exit Function
  If P3HasJointElements Or FSActive Or P6MixedUP Or P6ConsolActive Then Exit Function
  If Not P3BoundaryDispSatisfied() Or NumberOfMaterial < 1 Then Exit Function
  For m = 0 To NumberOfMaterial - 1
    If P6MaterialKindOf(m) <> "STRUCT_ELASTIC" Then
      If Abs(Material(m).fai - Material(m).psai) > 0.000000000001 Then Exit Function
    End If
  Next m
  ' The one-step associated return is a convex potential gradient. Do not
  ' assume that property for replayed multi-substep or coupled operators.
  For e = 0 To NumberOfElement - 1
    If P3IsElementActive(e) Then
      If Elem(e).IsJoint Then Exit Function
      For g = 0 To 3
        If Elem(e).P2LastSuccessfulSubsteps(g) > 1 Then Exit Function
      Next g
    End If
  Next e
  P3AssociatedPotentialEligible = True
End Function

Private Function P3ResidualDirectionWork(ByRef target() As Double, ByRef internal() As Double, ByRef direction() As Double) As Double
  Dim i As Long
  For i = 0 To lastDof
    If NodeCond(i) = 0 Then P3ResidualDirectionWork = P3ResidualDirectionWork + (target(i) - internal(i)) * direction(i)
  Next i
End Function

Private Function P3TryAssociatedPotentialWatchdog(ByRef incrementBase() As Double, ByRef targetForce() As Double, ByRef internalForce() As Double, ByRef correctionRatio As Double, ByRef localIteration As Long) As Boolean
  ' Associated, one-step continuum only. Along d, a convex potential has
  ' derivative -r.d. Positive endpoint r.d proves a descending trial segment.
  ' Intermediate force residuals may rise; accept the COMBINED correction only
  ' when the original free residual decreases. No state is committed here.
  Dim savedT() As Double, savedDirection() As Double, currentT() As Double, direction() As Double
  Dim i As Long, innerStep As Long, search As Long
  Dim originalNorm As Double, alpha As Double, firstAlpha As Double, oldWork As Double, newWork As Double, residualCap As Double
  Dim oldLinearResidual As Double, oldLinearIterations As Long, stepOK As Boolean, exhausted As Boolean, reason As String
  Dim errorNumber As Long, errorMessage As String, failedStatus As String, failedError As Long, failedElement As Long, failedGauss As Long
  Dim oldTrialFailNote As String
  On Error GoTo FatalTrial
  savedT = TDisp: savedDirection = Disp
  oldTrialFailNote = P3SrmTrialFailNote
  oldLinearResidual = P6IterativeLastResidual: oldLinearIterations = P6IterativeLastIterations
  If Not P3EvaluateTrialState(incrementBase, internalForce) Then GoTo FatalTrial
  P3UpdateResidualMetrics targetForce, internalForce
  originalNorm = ResidualNormFree: direction = savedDirection
  residualCap = 100# * originalNorm
  If 10# * P3ForceRef > residualCap Then residualCap = 10# * P3ForceRef
  For innerStep = 1 To 6
    currentT = TDisp
    oldWork = P3ResidualDirectionWork(targetForce, internalForce, direction)
    If Not P2IsFinite(oldWork) Or oldWork <= 0# Then reason = "NO_DESCENT_DIRECTION": GoTo RestoreTrial
    alpha = 1#: stepOK = False
    For search = 1 To 16
      P3RestoreCommittedMaterialState False
      For i = 0 To lastDof
        TDisp(i) = currentT(i)
        If NodeCond(i) = 0 Then TDisp(i) = currentT(i) + alpha * direction(i)
        UDisp(i) = TDisp(i)
      Next i
      P6LsNoteTry
      If Not P3EvaluateTrialState(incrementBase, internalForce) Then
        If P3MaterialFailureIsFatal() Then GoTo FatalTrial
        P3ClearTransientFailure
        GoTo NextAlpha
      End If
      P3UpdateResidualMetrics targetForce, internalForce
      If Not P2IsFinite(ResidualNormFree) Then GoTo NextAlpha
      If ResidualNormFree < originalNorm * (1# - 0.0001) Then
        For i = 0 To lastDof: Disp(i) = TDisp(i) - savedT(i): Next i
        P3ApplyCorrectionRatioFromDir 1#, savedT, correctionRatio
        P3LineSearchRetryCorrection = False: mLineSearchFailure = ""
        If innerStep = 1 Then firstAlpha = alpha
        P6LsNoteAccept firstAlpha, False: P6LsNoteQ originalNorm, ResidualNormFree
        IncrementLogLineSearchAlpha firstAlpha
        P6SolverEvent "ASSOCIATED_ENERGY_ACCEPT", "steps=" & CStr(innerStep) & ";first_alpha=" & CStr(firstAlpha) & ";before_norm=" & Format$(originalNorm, "0.000E+00") & ";after_norm=" & Format$(ResidualNormFree, "0.000E+00")
        P3RequestTangentRebuild "RESIDUAL_RECOVERY"
        NewtonProgressRecord localIteration, RelativeResidualFree
        P3TryAssociatedPotentialWatchdog = True
        Exit Function
      End If
      If Not P3AssociatedPotentialEligible() Then reason = "POTENTIAL_SCOPE": GoTo RestoreTrial
      newWork = P3ResidualDirectionWork(targetForce, internalForce, direction)
      If P2IsFinite(newWork) And ResidualNormFree <= residualCap Then
        If newWork >= 0.0001 * oldWork And newWork <= oldWork * (1# + 0.00000001) Then
          stepOK = True
          If innerStep = 1 Then firstAlpha = alpha
          P6SolverEvent "ASSOCIATED_ENERGY_STEP", "step=" & CStr(innerStep) & ";alpha=" & CStr(alpha) & ";work_before=" & Format$(oldWork, "0.000E+00") & ";work_after=" & Format$(newWork, "0.000E+00") & ";relres=" & Format$(RelativeResidualFree, "0.000E+00")
          FEMIoFlushEvents
          Exit For
        End If
      End If
NextAlpha:
      alpha = alpha * 0.5
    Next search
    If Not stepOK Then reason = "NO_POTENTIAL_STEP": GoTo RestoreTrial
    If innerStep = 6 Then reason = "LOOKAHEAD_LIMIT": GoTo RestoreTrial
    If localIteration >= P3GlobalIterationLimit(localIteration) Then exhausted = True: reason = "BUDGET": GoTo RestoreTrial
    For i = 0 To lastDof
      Disp(i) = 0#: force(i) = 0#
      If NodeCond(i) = 0 Then force(i) = targetForce(i) - internalForce(i)
    Next i
    If Not P3RebuildTangentFromSpmat() Then GoTo FatalTrial
    SetBoundaryCondition
    localIteration = localIteration + 1
    P3GlobalIterationCount = P3GlobalIterationCount + 1: P6PerfNewtonCount = P6PerfNewtonCount + 1
    If Not BandSolver() Then
      ' This operator belongs to an uncommitted look-ahead point. A singular
      ' trial direction does not invalidate the previously accepted state.
      If ResultStatus = RESULT_GLOBAL_SINGULAR And Not P3UserCancel And Not P3SearchFatal And AnalysisErrorNumber <> 18 Then
        P6SolverEvent "ASSOCIATED_ENERGY_LINEAR_REJECT", "operator=UNCOMMITTED_LOOKAHEAD;error=" & CStr(AnalysisErrorNumber)
        P3ClearTransientFailure
        reason = "TRIAL_LINEAR_SOLVE": GoTo RestoreTrial
      End If
      If P3IsFatalFailure() Then GoTo FatalTrial
      P3ClearTransientFailure
      reason = "LINEAR_SOLVE": GoTo RestoreTrial
    End If
    direction = Disp
  Next innerStep
RestoreTrial:
  P6SolverEvent "ASSOCIATED_ENERGY_REJECT", "reason=" & reason
  P3SrmTrialFailNote = oldTrialFailNote
  P3RestoreCommittedMaterialState False
  For i = 0 To lastDof: TDisp(i) = savedT(i): UDisp(i) = savedT(i): Disp(i) = savedDirection(i): Next i
  If Not P3EvaluateTrialState(incrementBase, internalForce) Then GoTo FatalTrial
  P3UpdateResidualMetrics targetForce, internalForce
  If Not P3RebuildTangentFromSpmat() Then GoTo FatalTrial
  P6IterativeLastResidual = oldLinearResidual: P6IterativeLastIterations = oldLinearIterations
  If exhausted Then P3SetGlobalBudgetFailure
  Exit Function
FatalTrial:
  errorNumber = Err.number: errorMessage = Err.description
  If errorNumber <> 0 Then
    If errorNumber = 7 Then
      SetAnalysisFailure RESULT_CAPACITY_ERROR, errorMessage, errorNumber, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
    Else
      SetAnalysisFailure RESULT_RUNTIME_ERROR, errorMessage, errorNumber, FailureElement, FailureGaussPoint, CurrentIncrement, CurrentIteration
    End If
    Err.Clear
  End If
  failedStatus = ResultStatus: failedError = AnalysisErrorNumber: errorMessage = AnalysisMessage
  failedElement = FailureElement: failedGauss = FailureGaussPoint
  On Error Resume Next
  P3RestoreCommittedMaterialState False
  For i = 0 To lastDof: TDisp(i) = savedT(i): UDisp(i) = savedT(i): Next i
  SetAnalysisFailure failedStatus, errorMessage, failedError, failedElement, failedGauss, CurrentIncrement, CurrentIteration
  P3LineSearchRetryCorrection = False: mLineSearchFailure = "ASSOCIATED_ENERGY_FATAL"
End Function

Private Function P3IncrementPotential(ByRef incrementBase() As Double, ByRef targetForce() As Double, ByRef potential As Double) As Boolean
  ' Associated backward-Euler return mapping is the elastic-metric projection.
  ' Its incremental potential has gradient equal to the actual internal force:
  ' sigma:de - 1/2*(sigma-sigma_n):C^-1:(sigma-sigma_n).
  ' This is a line-search merit only; the original force/correction/boundary
  ' convergence tests, budgets, constitutive update and physical K are unchanged.
  Dim k As Long, g As Long, j As Long, m As Long, i As Long
  Dim ex As Double, ey As Double, gammaXY As Double
  Dim sx As Double, sy As Double, sz As Double, tau As Double
  Dim dx As Double, dy As Double, dz As Double, dt As Double
  Dim complianceWork As Double, localValue As Double, young As Double, Poisson As Double
  P3IncrementPotential = False: potential = 0#
  If Not P3FlowPolicyIsDavis() Then Exit Function
  If P6MixedUP Or GWActive Or FSActive Or P3HasJointElements Then Exit Function
  Dim natPotRc As Long
  natPotRc = FEMMatIncrementPotential(incrementBase, targetForce, potential)
  If natPotRc = 0 Then P3IncrementPotential = True: Exit Function
  If natPotRc = 1 Then Exit Function
  For i = 0 To lastDof
    If NodeCond(i) <> 0 And Abs(Disp(i)) > 0.000000000001 Then Exit Function
  Next i
  For k = 0 To NumberOfElement - 1
    If P3IsElementActive(k) Then
      If Elem(k).IsJoint Or Elem(k).HourglassModeCount > 0 Then Exit Function
      m = Elem(k).MatNo
      If Abs(Material(m).fai - Material(m).psai) > 0.000000001 Then Exit Function
      young = Material(m).young: Poisson = Material(m).Poisson
      For g = 0 To 3
        If Elem(k).P2LastSuccessfulSubsteps(g) > 1 Then Exit Function
        ex = 0#: ey = 0#: gammaXY = 0#
        For j = 0 To 15
          ex = ex + Elem(k).bMat(0, j, g) * Elem(k).u(j)
          ey = ey + Elem(k).bMat(1, j, g) * Elem(k).u(j)
          gammaXY = gammaXY + Elem(k).bMat(2, j, g) * Elem(k).u(j)
        Next j
        sx = Elem(k).Stmat(0, g): sy = Elem(k).Stmat(1, g)
        tau = Elem(k).Stmat(2, g): sz = Elem(k).Stmat(16, g)
        dx = sx - Elem(k).mStmat(0, g): dy = sy - Elem(k).mStmat(1, g)
        dt = tau - Elem(k).mStmat(2, g): dz = sz - Elem(k).mStmat(16, g)
        complianceWork = (dx * dx + dy * dy + dz * dz - 2# * Poisson * (dx * dy + dy * dz + dz * dx) + 2# * (1# + Poisson) * dt * dt) / young
        localValue = sx * ex + sy * ey + tau * gammaXY - 0.5 * complianceWork
        potential = potential + localValue * Elem(k).dj(g) * Material(m).thickness
      Next g
    End If
  Next k
  For i = 0 To lastDof
    potential = potential - targetForce(i) * (TDisp(i) - incrementBase(i))
  Next i
  P3IncrementPotential = P2IsFinite(potential)
End Function

Private Function P3TrySymmetricCorrection(ByRef incrementBase() As Double, ByRef targetForce() As Double, ByRef internalForce() As Double, ByRef correctionRatio As Double, ByRef localIteration As Long) As Boolean
  ' A near-singular yielded tangent can give a direction whose entire fixed
  ' line-search window overshoots. Regularize ONLY the correction equation.
  ' OriginalMat is restored exactly before evaluating the material residual;
  ' no spring force, strength, load, acceptance threshold or budget is changed.
  Dim diagSaved() As Double, diagMagnitude As Double, trialDamping As Double
  Dim i As Long, attempt As Long, beforeNorm As Double, solved As Boolean
  Dim diagonalModified As Boolean, errorNumber As Long, errorText As String
  P3TrySymmetricCorrection = False
  If Not P3CanRegularizeCorrection() Then Exit Function
  On Error GoTo Failed
  ReDim diagSaved(0 To lastDof)
  If localIteration >= P3GlobalIterationLimit(localIteration) Then
    P3SetGlobalBudgetFailure
    Exit Function
  End If
  ' Build the unregularized trial state and tangent once at the current iterate.
  ' Rejected attempts restore TDisp, internalForce and OriginalMat identically,
  ' so subsequent damping attempts only adjust the diagonal of OriginalMat.
  If Not P3EvaluateTrialState(incrementBase, internalForce) Then Exit Function
  P3UpdateResidualMetrics targetForce, internalForce
  beforeNorm = ResidualNormFree
  P3MarkRestoredTangentDirty
  If Not P3RebuildTangentFromSpmat() Then Exit Function
  diagMagnitude = 0#
  For i = 0 To lastDof
    diagSaved(i) = OriginalMat(i, 0)
    If NodeCond(i) = 0 And Abs(diagSaved(i)) > diagMagnitude Then diagMagnitude = Abs(diagSaved(i))
  Next i
  If diagMagnitude <= 0# Or Not P2IsFinite(diagMagnitude) Then Exit Function
  For attempt = 0 To 5
    If localIteration >= P3GlobalIterationLimit(localIteration) Then
      P3SetGlobalBudgetFailure
      Exit Function
    End If
    For i = 0 To lastDof
      Disp(i) = 0#: force(i) = 0#
      If NodeCond(i) = 0 Then force(i) = targetForce(i) - internalForce(i)
    Next i
    trialDamping = diagMagnitude * 0.0001 * (10# ^ attempt)
    For i = 0 To lastDof
      If NodeCond(i) = 0 Then OriginalMat(i, 0) = diagSaved(i) + trialDamping
    Next i
    diagonalModified = True
    P6FactorReady = False
    SetBoundaryCondition
    localIteration = localIteration + 1
    P3GlobalIterationCount = P3GlobalIterationCount + 1
    P6PerfNewtonCount = P6PerfNewtonCount + 1
    P3SuppressFactorCapture = True
    solved = BandSolver()
    P3SuppressFactorCapture = False
    For i = 0 To lastDof: OriginalMat(i, 0) = diagSaved(i): Next i
    diagonalModified = False
    P6InvalidateNumericTangent
    If solved Then
      If P3ApplyLineSearch(incrementBase, targetForce, internalForce, correctionRatio, beforeNorm) Then
        P3RequestTangentRebuild "CORRECTION_ONLY_REGULARIZATION"
        P3MarkRestoredTangentDirty
        P6SolverEvent "SYMMETRIC_CORRECTION_ACCEPT", "damping=" & Format$(trialDamping, "0.000E+00") & ";relres=" & Format$(RelativeResidualFree, "0.000E+00") & ";correction=" & Format$(correctionRatio, "0.000E+00") & ";shared_iteration=" & CStr(localIteration)
        P3TrySymmetricCorrection = True
        Exit Function
      End If
      If Not P3TrialStateValid Then Exit Function
    End If
    If P3IsFatalFailure() Then Exit Function
    P3ClearTransientFailure
  Next attempt
  Exit Function
Failed:
  P3SuppressFactorCapture = False
  errorNumber = Err.number: errorText = Err.description
  On Error Resume Next
  If diagonalModified Then
    For i = 0 To lastDof: OriginalMat(i, 0) = diagSaved(i): Next i
  End If
  P6InvalidateNumericTangent
  On Error GoTo 0
  Err.Raise errorNumber, "P3TrySymmetricCorrection", errorText
End Function

Private Function P3CanRegularizeCorrection() As Boolean
  If P3UserCancel Or P3SearchFatal Then Exit Function
  If P6UseCSR Or P6MixedUP Or GWActive Or FSActive Or P3HasJointElements Then Exit Function
  P3CanRegularizeCorrection = P3FlowPolicyIsDavis() And P3BoundaryDispSatisfied()
End Function

Private Function P3InitializeK0(ByVal parameter As String) As Boolean
  Dim initialDisp() As Double, internal() As Double, i As Long, norm As Double
  If Not FEMK0Prepare(parameter) Then Exit Function
  ReDim initialDisp(0 To lastDof): ReDim internal(0 To lastDof)
  P3CommitMaterialState
  If Not P3EvaluateTrialState(initialDisp, internal) Then Exit Function
  For i = 0 To lastDof: norm = norm + P3SelfWeightForce(i) ^ 2: Next i
  P3ForceRef = Sqr(norm): If P3ForceRef < 0.000000000001 Then P3ForceRef = 0.000000000001
  P3UpdateResidualMetrics P3SelfWeightForce, internal
  If RelativeResidualFree > P3_RESIDUAL_TOLERANCE Or Not P3BoundaryDispSatisfied() Then
    SetAnalysisFailure RESULT_INPUT_ERROR, "K0初期応力が自重・拘束と釣り合いません。初期平衡にはGRAVITYを使用してください。", vbObjectError + 8255, -1, -1, 0, 0
    Exit Function
  End If
  P3CommitMaterialState
  P3CommitLoadLock True, False
  P3FinalInternalForce = internal
  P3GravityCommitted = True: P3PlanHasGravity = True: P3PlanHasApply = False
  P3InitializeK0 = True
End Function

' c=0, psi=0 is homogeneous in stress and strain amplitude. Evaluate
' at unit stress scale so absolute numerical floors cannot turn a small
' plastic/apex return into an elastic one. E, nu, phi, psi and flow are unchanged.
Public Function P2MaterialPointUpdate(ByRef inputState As P2_MaterialPointInput, ByRef outputState As P2_MaterialPointOutput, Optional ByVal allowAssociatedElasticCorrection As Boolean = False, Optional ByVal linearElastic As Boolean = False)
 Dim x As P2_MaterialPointInput, y As P2_MaterialPointOutput
 Dim stressNorm As Double, v As Double, i As Long, ok As Boolean
 On Error GoTo OriginalUpdate
 If linearElastic Or inputState.cohesion <> 0# Or inputState.dilationAngle <> 0# Or inputState.frictionAngle <= 0# Then GoTo OriginalUpdate
 If Not P2IsFinite(inputState.young) Or inputState.young <= 0# Then GoTo OriginalUpdate
 For i = 0 To 3
  If Not P2IsFinite(inputState.PreviousStress(i)) Then GoTo OriginalUpdate
  v = Abs(inputState.PreviousStress(i)): If v > stressNorm Then stressNorm = v
 Next i
 For i = 0 To 2
  If Not P2IsFinite(inputState.StrainIncrement(i)) Then GoTo OriginalUpdate
  v = inputState.young * Abs(inputState.StrainIncrement(i)): If v > stressNorm Then stressNorm = v
 Next i
 If Not P2IsFinite(stressNorm) Or stressNorm = 0# Then GoTo OriginalUpdate
 x = inputState
 For i = 0 To 3: x.PreviousStress(i) = x.PreviousStress(i) / stressNorm: Next i
 For i = 0 To 2: x.StrainIncrement(i) = x.StrainIncrement(i) / stressNorm: Next i
 On Error GoTo 0
 ok = P2MaterialPointUpdateUnscaled(x, y, allowAssociatedElasticCorrection, linearElastic)
 outputState = y
 For i = 0 To 3
  outputState.Stress(i) = outputState.Stress(i) * stressNorm
  outputState.TrialStress(i) = outputState.TrialStress(i) * stressNorm
  outputState.PlasticStrain(i) = outputState.PlasticStrain(i) * stressNorm
 Next i
 For i = 0 To 2: outputState.PrincipalStress(i) = outputState.PrincipalStress(i) * stressNorm: Next i
 outputState.PlasticMultiplier = outputState.PlasticMultiplier * stressNorm
 outputState.TrialYieldFunction = outputState.TrialYieldFunction * stressNorm
 outputState.YieldFunction = outputState.YieldFunction * stressNorm
 P2MaterialPointUpdate = ok
 Exit Function
OriginalUpdate:
 Err.Clear: On Error GoTo 0
 P2MaterialPointUpdate = P2MaterialPointUpdateUnscaled(inputState, outputState, allowAssociatedElasticCorrection, linearElastic)
End Function
