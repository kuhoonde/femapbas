' rbe2가 그대로있고, 솔리드나 메쉬가 있지만 달라서 연결이 끊어진경우 재연결. 반경은 mks 단위의 경우 m, mm쓰면 mm로 입력해야함.
' 단일 rbe 또는 다중 rbe선택가능
Option Explicit

' BATCH: rebuild multiple selected RBE2/RBE3 spiders using one shared 3D radius.
' Select all target RBEs, then their common attachment region(s).
' Snapshot target IDs before any subsequent selection dialog.
' Candidates: unique positive node IDs from selected solid faces or plate elements.
' Six modes: solid, plate or mixed; CAD or mesh-only.
' Plate support: standard linear/parabolic Plate (types 17/18), Tri/Quad only.
' Mixed mode intentionally pools the selected solid and plate nodes.
' Keep original BAS as backup. This revision requires FEMAP runtime testing.
' All nodes inside the radius are used; no quad topology/count requirement.
' No fallback outside the radius. Conflicting RBE ownership skips the spider.
' ALL old spider ends are replaced; center and element ID stay unchanged.
' One radius (model length units) applies independently to each selected RBE.
' Standard RBE3 only (no UM DOFs; uniform independent-node weights/DOFs).
' No node creation/deletion. Preview before writes; readback after writes.
Sub Main
    Dim App As femap.model
    Set App = GetObject(, "femap.model")
    Dim es As femap.Set, ss As femap.Set, ns As femap.Set
    Dim el As femap.Elem, chk As femap.Elem
    Dim sf As femap.Surface, nd As femap.Node
    Dim allRigids As femap.Set, rNodes As femap.Set, owner As Object
    Set es = App.feSet
    Set ss = App.feSet
    Set ns = App.feSet
    Set el = App.feElem
    Set chk = App.feElem
    Set sf = App.feSurface
    Set nd = App.feNode
    Set allRigids = App.feSet
    Set rNodes = App.feSet
    Set owner = CreateObject("Scripting.Dictionary")

    Dim rc As Long, eid As Long, nid As Long, ne As Long, nt As Long
    Dim i As Long, j As Long, k As Long, p As Long, m As Long, center As Long
    Dim selectedIDs() As Long, selectedCount As Long, targetCount As Long
    Dim targetIndex As Long, ignoredCount As Long
    Dim oldN As Long, newN As Long, planCount As Long
    Dim skipped As Long, written As Long, planned As Long
    Dim d2 As Double, radius As Double, radius2 As Double
    Dim cx As Double, cy As Double, cz As Double, maxD2 As Double
    Dim radiusText As String, reason As String, elemLabel As String, coord As Variant
    Dim isRbe3 As Boolean, asked As Boolean, allowRbe3 As Boolean
    Dim vNodes As Variant, vFace As Variant, vWeight As Variant, vDOF As Variant
    Dim ids() As Long, px() As Double, py() As Double, pz() As Double
    Dim reserved() As Long, picked() As Long, newNodes() As Long
    Dim planEid() As Long, planCenter() As Long, planType() As Boolean
    Dim planNodes() As Variant, planOld() As Variant, planN() As Long
    Dim planOldN() As Long, planDof() As Variant, planWeight() As Double
    Dim newFace() As Long, newWeight() As Double, newDOF() As Long
    Dim nv As Variant, fv As Variant, wv As Variant, dv As Variant, expectedOld As Variant
    Dim oldDof As Variant, rbNodes As Variant, rbFace As Variant, rbWeight As Variant, rbDof As Variant
    Dim rbCount As Long, removedConnected As Long, warnCount As Long
    Dim uniformWeight As Double, sameNode As Boolean, checkIndex As Long
    Dim sid As Long, nf As Long, f As Long, q As Long, rid As Long
    Dim faceElems As Variant, faceIds As Variant, fn As Variant
    Dim coordIds As Variant, coordXYZ As Variant, coordExists As Variant
    Dim ownerId As Long, nRigid As Long, readRigids As Long, key As String
    Dim faceTotal As Long, pointCount As Long
    Dim faceSeen As Object, conflict As Boolean
    Dim selectMode As Long, modeText As String
    Dim cadMode As Boolean, wantSolid As Boolean, wantPlate As Boolean
    Dim plateElems As femap.Set, plateNodes As femap.Set, plateSeen As Object
    Dim plateCount As Long, surfaceAccepted As Long, plateID As Long
    Set plateElems = App.feSet
    Set plateNodes = App.feSet
    Set plateSeen = CreateObject("Scripting.Dictionary")
    Dim emptyIDs(0 To 0) As Long, emptyFaces(0 To 0) As Long
    Dim origElems As Variant, origFaces As Variant
    Dim seenMeshFaces As Object, uniqueFaceCount As Long
    Set faceSeen = CreateObject("Scripting.Dictionary")
    On Error GoTo Failed

    If es.Select(FT_ELEM, True, "BATCH: Select ALL RBE2/RBE3 elements together") <> FE_OK Then Exit Sub
    selectedCount = es.Count
    If selectedCount = 0 Then Exit Sub

    ' Capture the selection before opening the face selection dialog.
    ' Ignore solid/shell/etc. elements accidentally included by box selection.
    ReDim selectedIDs(0 To selectedCount - 1)
    rc = es.Reset
    eid = es.Next
    Do While eid > 0
        If chk.Get(eid) <> FE_OK Then
            MsgBox "Cannot read selected element " & CStr(eid) & ". No changes made.", vbExclamation
            Exit Sub
        End If
        If chk.Type = 29 And chk.topology = 13 Then
            selectedIDs(targetCount) = eid
            targetCount = targetCount + 1
        Else
            ignoredCount = ignoredCount + 1
        End If
        eid = es.Next
    Loop
    If targetCount = 0 Then
        MsgBox "No standard RBE2/RBE3 elements selected.", vbExclamation
        Exit Sub
    End If
    rc = App.feAppMessage(FCM_NORMAL, "BATCH: " & CStr(targetCount) & " RBE targets selected; " & CStr(ignoredCount) & " other elements ignored.")
    If MsgBox("RBE2/RBE3 selected: " & CStr(targetCount) & vbCrLf & _
        "Other elements ignored: " & CStr(ignoredCount) & vbCrLf & vbCrLf & _
        "Choose common attachment region(s) for ALL selected RBEs." & vbCrLf & _
        "Each RBE uses its own center and the same search radius." & vbCrLf & _
        "Continue?", vbOKCancel Or vbQuestion, "Batch RBE rebuild") <> vbOK Then Exit Sub
    Do
        modeText = InputBox("Choose attachment mode:" & vbCrLf & _
            "1 = Solid CAD surface (original)" & vbCrLf & _
            "2 = Solid mesh faces (original / DAT)" & vbCrLf & _
            "3 = Plate CAD surface" & vbCrLf & _
            "4 = Plate mesh elements (DAT)" & vbCrLf & _
            "5 = Mixed Solid + Plate CAD surfaces" & vbCrLf & _
            "6 = Mixed Solid faces + Plate elements (DAT)", _
            "RBE attachment mode", "1")
        modeText = Trim$(modeText)
        If Len(modeText) = 0 Then Exit Sub
        Select Case modeText
            Case "1", "2", "3", "4", "5", "6"
                selectMode = CLng(modeText)
                Exit Do
        End Select
        MsgBox "Enter a mode from 1 to 6.", vbExclamation
    Loop
    cadMode = (selectMode = 1 Or selectMode = 3 Or selectMode = 5)
    wantSolid = (selectMode = 1 Or selectMode = 2 Or selectMode = 5 Or selectMode = 6)
    wantPlate = (selectMode = 3 Or selectMode = 4 Or selectMode = 5 Or selectMode = 6)
    If wantSolid And wantPlate Then
        If MsgBox("Mixed mode pools BOTH solid-face and plate-element nodes." & vbCrLf & _
            "Only choose the intended attachment parts; nearby layers may also be within the radius." & vbCrLf & _
            "Continue?", vbYesNo Or vbQuestion Or vbDefaultButton2) <> vbYes Then Exit Sub
    End If

    Do
        radiusText = InputBox("Enter the 3D search radius from each RBE center node." & vbCrLf & _
            "Use model length units (e.g. 5 for 5 mm in a mm model)." & vbCrLf & _
            "Only nodes on the selected attachment region(s) are eligible.", "RBE search radius", "5")
        If Len(Trim$(radiusText)) = 0 Then Exit Sub
        If IsNumeric(radiusText) Then
            radius = CDbl(radiusText)
            If radius > 0# Then Exit Do
        End If
        MsgBox "Enter a positive numeric radius.", vbExclamation
    Loop
    radius2 = radius * radius

    rc = App.feAppMessage(FCM_NORMAL, "--- RADIUS REBUILD: collecting attachment nodes ---")
    If cadMode Then
        If ss.Select(FT_SURFACE, True, "BATCH: Select common attachment CAD surfaces") <> FE_OK Then Exit Sub
        If ss.Count = 0 Then Exit Sub
        rc = ss.Reset
        sid = ss.Next
        Do While sid > 0
            If sf.Get(sid) <> FE_OK Then
                MsgBox "Cannot read selected surface " & CStr(sid), vbExclamation
                Exit Sub
            End If
            nf = 0
            rc = sf.ElementFaces(wantPlate, wantSolid, False, nf, faceElems, faceIds)
            If rc <> FE_OK Or nf < 1 Then
                MsgBox "No requested element faces on Surface " & CStr(sid) & _
                    ". Check attachment mode and mesh/geometry association.", vbExclamation
                Exit Sub
            End If
            surfaceAccepted = 0
            For f = 0 To nf - 1
                If chk.Get(CLng(faceElems(f))) <> FE_OK Then
                    MsgBox "Cannot read element " & CStr(faceElems(f)), vbExclamation
                    Exit Sub
                End If
                If wantSolid And (chk.Type = FET_L_SOLID Or chk.Type = FET_P_SOLID) Then
                    If Not AddSolidFace(chk, CLng(faceIds(f)), ns, faceSeen) Then Exit Sub
                    faceTotal = faceTotal + 1
                    surfaceAccepted = surfaceAccepted + 1
                ElseIf wantPlate And IsStandardPlate(chk) Then
                    If Not AddPlate(chk, CLng(faceElems(f)), ns, plateNodes, plateSeen, plateCount) Then Exit Sub
                    surfaceAccepted = surfaceAccepted + 1
                ElseIf wantPlate And (chk.Type = FET_L_PLATE Or chk.Type = FET_P_PLATE) Then
                    MsgBox "Unsupported plate topology on element " & CStr(faceElems(f)), vbExclamation
                    Exit Sub
                End If
            Next f
            If surfaceAccepted = 0 Then
                MsgBox "No supported attachment elements on surface " & CStr(sid), vbExclamation
                Exit Sub
            End If
            sid = ss.Next
        Loop
    Else
        If wantSolid Then
            origElems = emptyIDs
            origFaces = emptyFaces
            nf = 0
            rc = App.feGetElementFaces("BATCH: Select common exterior solid mesh faces", _
                0, origElems, origFaces, nf, faceElems, faceIds)
            If rc <> FE_OK Or nf < 1 Then Exit Sub
            Set seenMeshFaces = CreateObject("Scripting.Dictionary")
            For f = 0 To nf - 1
                key = CStr(faceElems(f)) & "/" & CStr(faceIds(f))
                If Not seenMeshFaces.Exists(key) Then
                    seenMeshFaces.Add key, True
                    If chk.Get(CLng(faceElems(f))) <> FE_OK Then
                        MsgBox "Cannot read solid element " & CStr(faceElems(f)), vbExclamation
                        Exit Sub
                    End If
                    If chk.Type <> FET_L_SOLID And chk.Type <> FET_P_SOLID Then
                        MsgBox "Select solid mesh faces only in this dialog. No changes made.", vbExclamation
                        Exit Sub
                    End If
                    If Not AddSolidFace(chk, CLng(faceIds(f)), ns, faceSeen) Then Exit Sub
                    faceTotal = faceTotal + 1
                End If
                If f > 0 And f Mod 2000 = 0 Then rc = App.feAppMessage(FCM_NORMAL, "  Faces read: " & CStr(f) & "/" & CStr(nf))
            Next f
        End If
        If wantPlate Then
            If plateElems.Select(FT_ELEM, True, "BATCH: Select common Plate mesh ELEMENTS (Tri/Quad)") <> FE_OK Then Exit Sub
            If plateElems.Count = 0 Then Exit Sub
            rc = plateElems.Reset
            plateID = plateElems.Next
            Do While plateID > 0
                If chk.Get(plateID) <> FE_OK Then
                    MsgBox "Cannot read selected element " & CStr(plateID), vbExclamation
                    Exit Sub
                End If
                If Not IsStandardPlate(chk) Then
                    MsgBox "Element " & CStr(plateID) & " is not a supported Plate Tri/Quad element." & vbCrLf & _
                        "Select only intended Plate elements. No changes made.", vbExclamation
                    Exit Sub
                End If
                If Not AddPlate(chk, plateID, ns, plateNodes, plateSeen, plateCount) Then Exit Sub
                plateID = plateElems.Next
            Loop
        End If
    End If
    If wantSolid And faceTotal = 0 Then
        MsgBox "No solid faces collected. Check selection and mode.", vbExclamation
        Exit Sub
    End If
    If wantPlate And plateCount = 0 Then
        MsgBox "No supported plate elements collected. Check selection and mode.", vbExclamation
        Exit Sub
    End If
    rc = App.feAppMessage(FCM_NORMAL, "Collected solid faces: " & CStr(faceTotal) & _
        "; unique Plate elements: " & CStr(plateCount))
    nt = ns.Count
    If nt < 3 Then
        MsgBox "Fewer than 3 attachment nodes.", vbExclamation
        Exit Sub
    End If
    rc = App.feAppMessage(FCM_NORMAL, "Collecting XYZ for " & CStr(nt) & " selected attachment nodes...")
    rc = nd.GetCoordArray2(ns.ID, nt, coordIds, coordExists, coordXYZ)
    If rc <> FE_OK Or nt < 3 Then
        MsgBox "Cannot read selected attachment coordinates.", vbExclamation
        Exit Sub
    End If
    ReDim ids(0 To nt - 1)
    ReDim px(0 To nt - 1)
    ReDim py(0 To nt - 1)
    ReDim pz(0 To nt - 1)
    ReDim reserved(0 To nt - 1)
    ReDim picked(0 To nt - 1)
    For p = 0 To nt - 1
        If Not CBool(coordExists(p)) Then
            MsgBox "Selected face node missing: " & CStr(coordIds(p)), vbExclamation
            Exit Sub
        End If
        ids(p) = CLng(coordIds(p))
        px(p) = CDbl(coordXYZ(3 * p))
        py(p) = CDbl(coordXYZ(3 * p + 1))
        pz(p) = CDbl(coordXYZ(3 * p + 2))
    Next p
    rc = App.feAppMessage(FCM_NORMAL, "Selected attachment coordinates ready: " & CStr(nt) & " nodes; " & CStr(faceTotal) & " solid faces; " & CStr(plateCount) & " Plate elements.")

    ' Index existing rigid connectivity once, rather than asking FEMAP for
    ' every element connected to each candidate node.
    rc = App.feAppMessage(FCM_NORMAL, "Indexing existing rigid elements (one pass)...")
    rc = allRigids.AddRule(29, FGD_ELEM_BYTYPE)
    If rc <> FE_OK Or allRigids.Count = 0 Then
        MsgBox "Could not index existing rigid elements. No changes made.", vbExclamation
        Exit Sub
    End If
    nRigid = allRigids.Count
    rc = allRigids.Reset
    rid = allRigids.Next
    Do While rid > 0
        rc = rNodes.Clear
        rc = rNodes.AddRule(rid, FGD_NODE_ONELEM)
        If rc <> FE_OK Or rNodes.Count = 0 Then
            MsgBox "Cannot index RBE " & CStr(rid) & ". No changes made.", vbExclamation
            Exit Sub
        End If
        rc = rNodes.Reset
        nid = rNodes.Next
        Do While nid > 0
            key = CStr(nid)
            If owner.Exists(key) Then
                If CLng(owner.Item(key)) <> rid Then owner.Item(key) = -1
            Else
                owner.Add key, rid
            End If
            nid = rNodes.Next
        Loop
        readRigids = readRigids + 1
        If readRigids Mod 100 = 0 Then rc = App.feAppMessage(FCM_NORMAL, "  Rigids indexed: " & CStr(readRigids) & "/" & CStr(nRigid))
        rid = allRigids.Next
    Loop
    rc = App.feAppMessage(FCM_NORMAL, "Rigid index ready: " & CStr(readRigids) & " elements.")

    ne = targetCount
    ReDim planEid(0 To ne - 1)
    ReDim planCenter(0 To ne - 1)
    ReDim planType(0 To ne - 1)
    ReDim planNodes(0 To ne - 1)
    ReDim planOld(0 To ne - 1)
    ReDim planN(0 To ne - 1)
    ReDim planOldN(0 To ne - 1)
    ReDim planDof(0 To ne - 1)
    ReDim planWeight(0 To ne - 1)
    rc = App.feAppMessage(FCM_NORMAL, "--- RADIUS REBUILD PREVIEW (no model changes) ---")
    rc = App.feAppMessage(FCM_NORMAL, "3D radius: " & CStr(radius) & " model units; no fallback outside radius.")

    For targetIndex = 0 To targetCount - 1
        eid = selectedIDs(targetIndex)
        reason = ""
        rc = App.feAppMessage(FCM_NORMAL, "BATCH " & CStr(targetIndex + 1) & "/" & CStr(targetCount) & _
            ": finding attachment nodes within radius for RBE " & CStr(eid) & "...")
        newN = 0
        removedConnected = 0
        maxD2 = 0#
        If el.Get(eid) <> FE_OK Then
            reason = "Cannot read element"
            GoTo SkipElem
        End If
        If el.Type <> 29 Or el.topology <> 13 Then
            reason = "Not a standard RBE2/RBE3"
            GoTo SkipElem
        End If
        isRbe3 = el.RigidInterpolate
        elemLabel = "RBE2"
        If isRbe3 Then
            elemLabel = "RBE3"
            If Not asked Then
                allowRbe3 = (MsgBox("Confirm selected RBE3 elements use NO custom UM DOFs." & vbCrLf & _
                    "No skips RBE3. Non-uniform weights/DOFs are skipped automatically.", _
                    vbYesNo Or vbQuestion Or vbDefaultButton2, "RBE3 safety check") = vbYes)
                asked = True
            End If
            If Not allowRbe3 Then
                reason = "RBE3 without UM not confirmed"
                GoTo SkipElem
            End If
        End If
        center = el.node(0)
        If center <= 0 Then
            reason = "Missing center/reference node"
            GoTo SkipElem
        End If
        If App.feCoordOnNode(center, coord) <> FE_OK Then
            reason = "Cannot read center/reference coordinates"
            GoTo SkipElem
        End If
        cx = CDbl(coord(0))
        cy = CDbl(coord(1))
        cz = CDbl(coord(2))
        rc = el.GetNodeList(0, oldN, vNodes, vFace, vWeight, vDOF)
        If rc <> FE_OK Or oldN < 1 Then
            reason = "No readable old spider list"
            GoTo SkipElem
        End If
        uniformWeight = 0#
        If isRbe3 Then uniformWeight = CDbl(vWeight(0))
        ' Changing node count requires a common per-node DOF/weight template.
        For i = 0 To oldN - 1
            If isRbe3 Then
                If Abs(CDbl(vWeight(i)) - uniformWeight) > 0.000000000001 * (1# + Abs(uniformWeight)) Then
                    reason = "Non-uniform RBE3 weights; needs manual redistribution"
                    GoTo SkipElem
                End If
            End If
            For k = 0 To 5
                If CLng(vDOF(6 * i + k)) <> CLng(vDOF(k)) Then
                    reason = "Non-uniform spider DOFs; needs manual redistribution"
                    GoTo SkipElem
                End If
            Next k
        Next i

        ' Check each unique candidate node against the 3D radius.
        ' A conflict skips this RBE rather than silently making an asymmetric spider.
        conflict = False
        For j = 0 To nt - 1
            If ids(j) <> center Then
                d2 = (px(j) - cx) ^ 2 + (py(j) - cy) ^ 2 + (pz(j) - cz) ^ 2
                If d2 <= radius2 Then
                    ownerId = 0
                    key = CStr(ids(j))
                    If owner.Exists(key) Then ownerId = CLng(owner.Item(key))
                    If reserved(j) <> 0 Or (ownerId <> 0 And ownerId <> eid) Then
                        conflict = True
                        reason = "Radius includes node " & key & " used by another RBE."
                        Exit For
                    End If
                    picked(newN) = j
                    newN = newN + 1
                    If d2 > maxD2 Then maxD2 = d2
                End If
            End If
        Next j
        If conflict Then GoTo SkipElem
        If newN < 1 Then
            reason = "No eligible selected attachment node inside radius"
            GoTo SkipElem
        End If
        If isRbe3 Then
            If Not NonCollinear(picked, newN, px, py, pz) Then
                reason = "Radius does not provide 3 non-collinear RBE3 targets"
                GoTo SkipElem
            End If
        End If

        ReDim newNodes(0 To newN - 1)
        For i = 0 To newN - 1
            newNodes(i) = ids(picked(i))
        Next i
        ' Note every old leg removed. Do not scan whole-model connectivity.
        ' Some may still be attached to another part; user must inspect preview.
        For i = 0 To oldN - 1
            sameNode = False
            For j = 0 To newN - 1
                If CLng(vNodes(i)) = newNodes(j) Then sameNode = True
            Next j
            If Not sameNode Then
                removedConnected = removedConnected + 1
            End If
        Next i
        If removedConnected > 0 Then
            warnCount = warnCount + removedConnected
            rc = App.feAppMessage(FCM_NORMAL, "WARNING " & CStr(eid) & ": " & CStr(removedConnected) & _
                " old entries will be removed (may include still-connected nodes).")
        End If
        For i = 0 To newN - 1
            reserved(picked(i)) = eid
        Next i
        nv = newNodes
        planEid(planCount) = eid
        planCenter(planCount) = center
        planType(planCount) = isRbe3
        planNodes(planCount) = nv
        planOld(planCount) = vNodes
        planN(planCount) = newN
        planOldN(planCount) = oldN
        planDof(planCount) = vDOF
        planWeight(planCount) = uniformWeight
        planCount = planCount + 1
        planned = planned + newN
        rc = App.feAppMessage(FCM_NORMAL, elemLabel & " " & CStr(eid) & ", center " & CStr(center) & _
            ": old " & CStr(oldN) & " -> new " & CStr(newN) & "; radius " & CStr(radius) & _
            "; farthest node " & CStr(Sqr(maxD2)))
        GoTo NextElem
SkipElem:
        skipped = skipped + 1
        rc = App.feAppMessage(FCM_NORMAL, "SKIP " & CStr(eid) & ": " & reason)
NextElem:
    Next targetIndex

    If planCount = 0 Then
        MsgBox "No spiders can be rebuilt. See FEMAP Messages for reasons.", vbInformation
        Exit Sub
    End If
    If MsgBox("BATCH radius rebuild: " & CStr(radius) & " model units." & vbCrLf & _
        "RBE2/RBE3 selected: " & CStr(targetCount) & vbCrLf & _
        "Common candidate nodes: " & CStr(nt) & vbCrLf & _
        "RBE2/RBE3 to update: " & CStr(planCount) & vbCrLf & _
        "New spider entries: " & CStr(planned) & vbCrLf & "Skipped: " & CStr(skipped) & vbCrLf & _
        "Old entries being removed: " & CStr(warnCount) & vbCrLf & vbCrLf & _
        "ALL old spider ends of each listed RBE will be replaced. Other-side connections may be lost." & vbCrLf & _
        "Check FEMAP Messages. Apply changes?", vbYesNo Or vbQuestion Or vbDefaultButton2, _
        "Confirm radius rebuild") <> vbYes Then Exit Sub

    For m = 0 To planCount - 1
        eid = planEid(m)
        If el.Get(eid) <> FE_OK Then GoTo WriteFailed
        If el.Type <> 29 Or el.topology <> 13 Then GoTo WriteFailed
        If CBool(el.RigidInterpolate) <> planType(m) Then GoTo WriteFailed
        If el.node(0) <> planCenter(m) Then GoTo WriteFailed
        rc = el.GetNodeList(0, oldN, vNodes, vFace, vWeight, vDOF)
        If rc <> FE_OK Or oldN <> planOldN(m) Then GoTo WriteFailed
        oldDof = planDof(m)
        expectedOld = planOld(m)
        For i = 0 To oldN - 1
            If CLng(vNodes(i)) <> CLng(expectedOld(i)) Then GoTo WriteFailed
            If planType(m) Then
                If Abs(CDbl(vWeight(i)) - planWeight(m)) > 0.000000000001 * (1# + Abs(planWeight(m))) Then GoTo WriteFailed
            End If
            For k = 0 To 5
                If CLng(vDOF(6 * i + k)) <> CLng(oldDof(6 * i + k)) Then GoTo WriteFailed
            Next k
        Next i
        newN = planN(m)
        nv = planNodes(m)
        ReDim newFace(0 To newN - 1)
        ReDim newWeight(0 To newN - 1)
        ReDim newDOF(0 To 6 * newN - 1)
        For i = 0 To newN - 1
            newFace(i) = 0
            newWeight(i) = planWeight(m)
            For k = 0 To 5
                newDOF(6 * i + k) = CLng(oldDof(k))
            Next k
        Next i
        fv = newFace
        wv = newWeight
        dv = newDOF
        rc = el.PutNodeList(0, newN, nv, fv, wv, dv)
        If rc <> FE_OK Then GoTo WriteFailed
        rc = el.Put(eid)
        If rc <> FE_OK Then GoTo WriteFailed
        written = written + 1
        If el.Get(eid) <> FE_OK Then GoTo WriteFailed
        If el.node(0) <> planCenter(m) Or CBool(el.RigidInterpolate) <> planType(m) Then GoTo WriteFailed
        rc = el.GetNodeList(0, rbCount, rbNodes, rbFace, rbWeight, rbDof)
        If rc <> FE_OK Or rbCount <> newN Then GoTo WriteFailed
        ' Order-independent readback: same IDs and preserved uniform settings.
        For i = 0 To rbCount - 1
            checkIndex = -1
            For j = 0 To newN - 1
                If CLng(rbNodes(i)) = CLng(nv(j)) Then checkIndex = j
            Next j
            If checkIndex < 0 Then GoTo WriteFailed
            If planType(m) Then
                If Abs(CDbl(rbWeight(i)) - planWeight(m)) > 0.000000000001 * (1# + Abs(planWeight(m))) Then GoTo WriteFailed
            End If
            For k = 0 To 5
                If CLng(rbDof(6 * i + k)) <> CLng(oldDof(k)) Then GoTo WriteFailed
            Next k
        Next i
        rc = App.feAppMessage(FCM_NORMAL, "UPDATED " & CStr(eid) & " with " & CStr(newN) & " nodes")
    Next m
    rc = App.feViewRegenerate(0)
    MsgBox "Batch completed: " & CStr(written) & " / " & CStr(targetCount) & " spiders updated." & vbCrLf & _
        CStr(skipped) & " skipped. " & CStr(ignoredCount) & " non-RBE elements ignored." & vbCrLf & _
        "Old floating nodes were not deleted. Inspect connections and run MPC/model checks.", vbInformation
    Exit Sub

WriteFailed:
    rc = App.feAppMessage(FCM_NORMAL, "STOP: write/readback failed at element " & CStr(eid))
    MsgBox "Stopped at RBE " & CStr(eid) & ". Writes completed: " & CStr(written) & _
        ". The current element may have changed. Inspect or restore backup.", vbCritical
    Exit Sub
Failed:
    MsgBox "API error " & CStr(Err.Number) & ": " & Err.Description & vbCrLf & _
        "Writes completed: " & CStr(written) & ". Check model backup.", vbCritical
End Sub

' Conservative geometric check: at least 3 non-collinear target locations.
Private Function NonCollinear(ByRef picked() As Long, ByVal n As Long, _
    ByRef x() As Double, ByRef y() As Double, ByRef z() As Double) As Boolean
    Dim i As Long, a As Long, b As Long, c As Long
    Dim ux As Double, uy As Double, uz As Double, vx As Double, vy As Double, vz As Double
    Dim d As Double, longest As Double, crossX As Double, crossY As Double, crossZ As Double
    NonCollinear = False
    If n < 3 Then Exit Function
    a = picked(0)
    For i = 1 To n - 1
        c = picked(i)
        d = (x(c) - x(a)) ^ 2 + (y(c) - y(a)) ^ 2 + (z(c) - z(a)) ^ 2
        If d > longest Then
            longest = d
            b = c
        End If
    Next i
    If longest <= 0# Then Exit Function
    ux = x(b) - x(a)
    uy = y(b) - y(a)
    uz = z(b) - z(a)
    For i = 1 To n - 1
        c = picked(i)
        vx = x(c) - x(a)
        vy = y(c) - y(a)
        vz = z(c) - z(a)
        crossX = uy * vz - uz * vy
        crossY = uz * vx - ux * vz
        crossZ = ux * vy - uy * vx
        If crossX * crossX + crossY * crossY + crossZ * crossZ > 0.000000000001 * longest * longest Then
            NonCollinear = True
            Exit Function
        End If
    Next i
End Function

' Standard Plate type and topology; excludes other planar element formulations.
Private Function IsStandardPlate(ByRef e As femap.Elem) As Boolean
    IsStandardPlate = False
    If e.Type <> FET_L_PLATE And e.Type <> FET_P_PLATE Then Exit Function
    Select Case e.topology
        Case 2, 3, 4, 5 ' Tri3, Tri6, Quad4, Quad8
            IsStandardPlate = True
    End Select
End Function

' Solid path: never include nodes from unselected faces of the solid element.
Private Function AddSolidFace(ByRef e As femap.Elem, ByVal faceID As Long, _
    ByRef ns As femap.Set, ByRef seen As Object) As Boolean
    Dim rc As Long, q As Long, nid As Long, n As Long, fn As Variant, key As String
    AddSolidFace = False
    seen.RemoveAll
    rc = e.GetFaceNodes(faceID, fn)
    If rc <> FE_OK Then
        MsgBox "Cannot read solid face nodes for element " & CStr(e.ID), vbExclamation
        Exit Function
    End If
    For q = LBound(fn) To UBound(fn)
        nid = CLng(fn(q))
        If nid > 0 Then
            key = CStr(nid)
            If Not seen.Exists(key) Then
                seen.Add key, True
                rc = ns.Add(nid)
                n = n + 1
            End If
        End If
    Next q
    If n < 3 Then
        MsgBox "Invalid solid face on element " & CStr(e.ID) & ", face " & CStr(faceID), vbExclamation
        Exit Function
    End If
    AddSolidFace = True
End Function

' Plate path: retrieve actual element connectivity, not a solid face or shell edge.
' The same node set rule is used by the original BAS for the rigid ownership index.
Private Function AddPlate(ByRef e As femap.Elem, ByVal eid As Long, _
    ByRef ns As femap.Set, ByRef tmp As femap.Set, ByRef seen As Object, _
    ByRef plateCount As Long) As Boolean
    Dim rc As Long, nid As Long, expected As Long, key As String
    AddPlate = False
    key = CStr(eid)
    If seen.Exists(key) Then
        AddPlate = True
        Exit Function
    End If
    Select Case e.topology
        Case 2: expected = 3
        Case 3: expected = 6
        Case 4: expected = 4
        Case 5: expected = 8
        Case Else: Exit Function
    End Select
    rc = tmp.Clear
    rc = tmp.AddRule(eid, FGD_NODE_ONELEM)
    If rc <> FE_OK Or tmp.Count <> expected Then
        MsgBox "Invalid or incomplete Plate connectivity on element " & CStr(eid) & _
            ". Expected " & CStr(expected) & " unique nodes; found " & CStr(tmp.Count), vbExclamation
        Exit Function
    End If
    rc = tmp.Reset
    nid = tmp.Next
    Do While nid > 0
        rc = ns.Add(nid)
        nid = tmp.Next
    Loop
    seen.Add key, True
    plateCount = plateCount + 1
    AddPlate = True
End Function
