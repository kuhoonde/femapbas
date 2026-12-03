Option Explicit

' FEMAP WinWrap Basic - Cylindrical Glue V3, Solid / Plate integrated.
' Based on the supplied Solid V2. CAD cylindrical surfaces with associated mesh.
' Auto-detect each side independently: standard solid or standard Plate (Tri3/6, Quad4/8).
' Mixed element families on ONE side are rejected to prevent ambiguous attachment.
' Solid RBE2 mask 123; Plate RBE2 mask 123 (default) or 123456 by explicit choice.
' Plate radial offset is USER supplied: physical glue radius minus selected CAD radius.
' Positive offset is away from axis; negative toward axis. Zero if CAD is actual glue face.
' Account for thickness, property/element reference offsets yourself; no automatic inference.
' Physical glue radii determine patch arc length and coincident CBUSH midpoint.
' Actual mesh nodes are never moved. Existing entities and property are never edited.
' Existing V2 footprint, axis, coordinate system and CBUSH construction retained.
' No merge/equivalence of the two coincident center nodes. Test on saved model copy.
' CAD-less mesh/DAT, laminate and noncylindrical surfaces not supported in this version.

Const PI As Double = 3.14159265358979

Sub Main
    Dim App As femap.model
    Set App = GetObject(, "femap.model")
    Dim inner As femap.Set, outer As femap.Set, props As femap.Set, swapSet As femap.Set
    Set inner = App.feSet
    Set outer = App.feSet
    Set props = App.feSet
    Dim pr As femap.Prop, nd As femap.Node, el As femap.Elem, cs As femap.CSys
    Set pr = App.feProp
    Set nd = App.feNode
    Set el = App.feElem
    Set cs = App.feCSys
    Dim axisBase As Variant, axis As Variant, first As Variant, radial As Variant, tangent As Variant
    Dim ringCenter As Variant, d As Variant, u As Variant, midXYZ As Variant
    Dim xPoint As Variant, yPoint As Variant, checkA As Variant, checkB As Variant
    Dim innerIDs As Variant, innerXYZ As Variant, outerIDs As Variant, outerXYZ As Variant
    Dim innerPolar As Variant, outerPolar As Variant, swapArray As Variant
    Dim planIn() As Variant, planOut() As Variant, planMid() As Variant, planU() As Variant
    Dim nIn As Long, nOut As Long, n As Long, i As Long, k As Long, pid As Long, rc As Long
    Dim sid As Long, rIn As Double, rOut As Double, diameter As Double, h As Double
    Dim theta As Double, rMid As Double, numericCount As Double, swapRadius As Double
    Dim swapCount As Long, aIDs As String, bIDs As String, innerLabel As String, outerLabel As String
    Dim s As String, stage As String, why As String, msg As String, orderText As String
    Dim occupied As Object, planned As Object, testNodes As Variant
    Dim nCreated As Long, eCreated As Long, cCreated As Long, done As Long
    Dim nodeA As Long, nodeB As Long, cid As Long, eid As Long
    Dim creating As Boolean
    Dim kindIn As Long, kindOut As Long, swapKind As Long
    Dim dofIn As Long, dofOut As Long, swapDof As Long
    Dim cadIn As Double, cadOut As Double, offIn As Double, offOut As Double
    Dim swapValue As Double, cadDelta As Double, glueDelta As Double
    On Error GoTo RuntimeError

    If inner.Select(FT_SURFACE, True, "Side A: select cylindrical attachment surface(s) on first part") <> FE_OK Then Exit Sub
    If inner.Count = 0 Then Exit Sub
    If outer.Select(FT_SURFACE, True, "Side B: select opposing cylindrical attachment surface(s) on second part") <> FE_OK Then Exit Sub
    If outer.Count = 0 Then Exit Sub
    aIDs = SurfaceIDs(inner)
    bIDs = SurfaceIDs(outer)
    If Len(aIDs) = 0 Or Len(bIDs) = 0 Then Exit Sub
    rc = App.feAppMessage(FCM_NORMAL, "--- CYLINDRICAL GLUE V3: selected surfaces (no changes) ---")
    rc = App.feAppMessage(FCM_NORMAL, "Side A Surface IDs: " & aIDs)
    rc = App.feAppMessage(FCM_NORMAL, "Side B Surface IDs: " & bIDs)
    rc = inner.Reset
    sid = inner.Next
    stage = "Extracting cylinder axis from Surface " & CStr(sid)
    If App.feVectorAxisOfSurface(sid, axisBase, axis) <> FE_OK Then GoTo Rejected
    If LengthOf(axis) < 0.000000001 Then GoTo Rejected
    axis = ScaleV(axis, 1# / LengthOf(axis))
    ' Choose a stable sign for the optical axis independent of surface orientation.
    k = 0
    For i = 1 To 2
        If Abs(CDbl(axis(i))) > Abs(CDbl(axis(k))) Then k = i
    Next i
    If CDbl(axis(k)) < 0# Then axis = ScaleV(axis, -1#)
    rc = App.feAppMessage(FCM_NORMAL, "Reference axis base=" & VecText(axisBase) & "; direction=" & VecText(axis))

    stage = "Picking first glue center"
    If App.feCoordPick("First glue center: desired height and angle (pick point/node or enter XYZ)", first) <> FE_OK Then Exit Sub
    d = SubV(first, axisBase)
    h = DotV(d, axis)
    ringCenter = AddV(axisBase, ScaleV(axis, h))
    radial = SubV(first, ringCenter)
    If LengthOf(radial) < 0.000000001 Then
        why = "First glue point must be off the cylinder axis."
        GoTo Rejected
    End If
    radial = ScaleV(radial, 1# / LengthOf(radial))
    tangent = CrossV(axis, radial)

    s = InputBox("Number of equally spaced glue spots (360 degrees)." & vbCrLf & _
        "Use 1 to test a single connection.", "Glue count", "24")
    If Len(Trim(s)) = 0 Then Exit Sub
    If Not IsNumeric(s) Then GoTo BadInput
    numericCount = CDbl(s)
    If numericCount < 1# Or numericCount > 720# Then GoTo BadInput
    If numericCount <> Fix(numericCount) Then GoTo BadInput
    n = CLng(numericCount)
    s = InputBox("Glue DIAMETER (not radius), in model length units." & vbCrLf & _
        "Nodes are selected only on each chosen cylindrical surface.", "Glue diameter")
    If Len(Trim(s)) = 0 Then Exit Sub
    If Not IsNumeric(s) Then GoTo BadInput
    diameter = CDbl(s)
    If diameter <= 0# Then GoTo BadInput

    If props.Select(FT_PROP, False, "Select ONE existing 6-DOF CBUSH property (K1 through K6)") <> FE_OK Then Exit Sub
    If props.Count <> 1 Then Exit Sub
    rc = props.Reset
    pid = props.Next
    stage = "Reading selected property"
    If pr.Get(pid) <> FE_OK Then GoTo Rejected
    If pr.Type <> 6 Then
        why = "Property is not Spring/Damper."
        GoTo Rejected
    End If
    If MsgBox("Property " & CStr(pid) & ": " & pr.title & vbCrLf & _
        "Confirm its Type is CBUSH (NOT Other or CBUSH1D), with your K1-K6." & vbCrLf & _
        "The property will not be modified.", vbYesNo Or vbQuestion Or vbDefaultButton2, "Check CBUSH property") <> vbYes Then Exit Sub

    stage = "Reading Side A mesh and CAD cylinder radius"
    rc = App.feAppMessage(FCM_NORMAL, "--- CYLINDRICAL GLUE PREVIEW (no model changes) ---")
    If Not CollectSide(App, inner, axisBase, axis, innerIDs, innerXYZ, nIn, cadIn, kindIn, why) Then GoTo Rejected
    rc = App.feAppMessage(FCM_NORMAL, "SIDE A: " & FamilyText(kindIn) & "; CAD radius=" & CStr(cadIn) & "; Surface IDs=" & aIDs)
    stage = "Reading Side B mesh and CAD cylinder radius"
    If Not CollectSide(App, outer, axisBase, axis, outerIDs, outerXYZ, nOut, cadOut, kindOut, why) Then GoTo Rejected
    rc = App.feAppMessage(FCM_NORMAL, "SIDE B: " & FamilyText(kindOut) & "; CAD radius=" & CStr(cadOut) & "; Surface IDs=" & bIDs)
    stage = "Configuring attachment DOFs and physical glue radii"
    If Not ConfigureSide("A", kindIn, cadIn, dofIn, offIn) Then Exit Sub
    If Not ConfigureSide("B", kindOut, cadOut, dofOut, offOut) Then Exit Sub
    rIn = cadIn + offIn
    rOut = cadOut + offOut
    rc = App.feAppMessage(FCM_NORMAL, "SIDE A: CAD=" & CStr(cadIn) & "; offset=" & CStr(offIn) & "; glue R=" & CStr(rIn) & "; DOF=" & DofText(dofIn))
    rc = App.feAppMessage(FCM_NORMAL, "SIDE B: CAD=" & CStr(cadOut) & "; offset=" & CStr(offOut) & "; glue R=" & CStr(rOut) & "; DOF=" & DofText(dofOut))
    If rIn <= 0# Or rOut <= 0# Then
        why = "Physical glue radii must be positive. Check signed offsets."
        GoTo Rejected
    End If
    cadDelta = cadOut - cadIn
    glueDelta = rOut - rIn
    ' Do not silently swap sides if an offset has made physical faces cross.
    If (kindIn = 2 Or kindOut = 2) And cadDelta * glueDelta < 0# Then
        why = "Offsets reverse the CAD radius order (possible overlap/interference). Check physical faces."
        GoTo Rejected
    End If
    If kindIn = 2 Or kindOut = 2 Then
        If Abs(glueDelta) <= 0.000000001 * (1# + rIn + rOut) Then
            If MsgBox("Physical glue radii are coincident or almost equal." & vbCrLf & _
                "Confirm this is intentional and the sides are distinct parts.", _
                vbYesNo Or vbQuestion Or vbDefaultButton2, "Check physical gap") <> vbYes Then Exit Sub
        End If
    End If
    stage = "Checking selected cylinder order"
    innerLabel = aIDs
    outerLabel = bIDs
    orderText = "A=inner, B=outer"
    If rOut < rIn Then
        rc = App.feAppMessage(FCM_NORMAL, "Selection order reversed: B has the smaller radius. Proposed inner=B; outer=A.")
        msg = "Side A radius: " & CStr(rIn) & vbCrLf & _
            "Side B radius: " & CStr(rOut) & vbCrLf & _
            "Absolute gap: " & CStr(rIn - rOut) & vbCrLf & _
            "Side B will become inner; Side A will become outer." & vbCrLf & _
            "Confirm these are the intended opposing glue faces (not another step or interference)." & vbCrLf & _
            "No = stop without model changes."
        If MsgBox(msg, vbYesNo Or vbQuestion Or vbDefaultButton2, "Reverse radius order?") <> vbYes Then Exit Sub
        swapRadius = rIn
        rIn = rOut
        rOut = swapRadius
        swapKind = kindIn
        kindIn = kindOut
        kindOut = swapKind
        swapDof = dofIn
        dofIn = dofOut
        dofOut = swapDof
        swapValue = cadIn
        cadIn = cadOut
        cadOut = swapValue
        swapValue = offIn
        offIn = offOut
        offOut = swapValue
        swapCount = nIn
        nIn = nOut
        nOut = swapCount
        swapArray = innerIDs
        innerIDs = outerIDs
        outerIDs = swapArray
        swapArray = innerXYZ
        innerXYZ = outerXYZ
        outerXYZ = swapArray
        Set swapSet = inner
        Set inner = outer
        Set outer = swapSet
        innerLabel = bIDs
        outerLabel = aIDs
        orderText = "B=inner, A=outer (reversed)"
    End If
    rc = App.feAppMessage(FCM_NORMAL, "FINAL order: " & orderText)
    rc = App.feAppMessage(FCM_NORMAL, "FINAL inner Surface IDs=" & innerLabel & "; outer Surface IDs=" & outerLabel)
    rc = App.feAppMessage(FCM_NORMAL, "INNER " & FamilyText(kindIn) & "; CAD R=" & CStr(cadIn) & "; offset=" & CStr(offIn) & "; DOF=" & DofText(dofIn))
    rc = App.feAppMessage(FCM_NORMAL, "OUTER " & FamilyText(kindOut) & "; CAD R=" & CStr(cadOut) & "; offset=" & CStr(offOut) & "; DOF=" & DofText(dofOut))
    If diameter >= PI * rIn Then
        why = "Glue diameter too large for this cylinder."
        GoTo Rejected
    End If
    If n > 1 Then
        If diameter >= 2# * PI * rIn / n Then
            why = "Glue diameter too large for the circumferential spacing; footprints would touch/overlap."
            GoTo Rejected
        End If
    End If
    rMid = (rIn + rOut) / 2#
    rc = App.feAppMessage(FCM_NORMAL, "Inner radius=" & CStr(rIn) & "; outer radius=" & CStr(rOut) & "; gap=" & CStr(rOut - rIn))
    rc = App.feAppMessage(FCM_NORMAL, "CBUSH midpoint radius=" & CStr(rMid))
    rc = App.feAppMessage(FCM_NORMAL, "Axis=" & VecText(axis) & "; row center=" & VecText(ringCenter))
    rc = App.feAppMessage(FCM_NORMAL, "Surface nodes: inner=" & CStr(nIn) & ", outer=" & CStr(nOut))
    rc = App.feAppMessage(FCM_NORMAL, "Diameter=" & CStr(diameter) & "; pitch=" & CStr(360# / n) & " degrees; Property=" & CStr(pid))

    stage = "Caching cylindrical coordinates for fast footprint searches"
    innerPolar = PolarCache(innerXYZ, nIn, ringCenter, axis, radial, tangent)
    outerPolar = PolarCache(outerXYZ, nOut, ringCenter, axis, radial, tangent)

    stage = "Indexing existing rigid connections"
    Set occupied = CreateObject("Scripting.Dictionary")
    Set planned = CreateObject("Scripting.Dictionary")
    If Not ExistingRigidNodes(App, occupied, why) Then GoTo Rejected
    ReDim planIn(0 To n - 1)
    ReDim planOut(0 To n - 1)
    ReDim planMid(0 To n - 1)
    ReDim planU(0 To n - 1)
    For i = 0 To n - 1
        stage = "Planning glue " & CStr(i + 1) & ": inner footprint"
        theta = 2# * PI * i / n
        u = AddV(ScaleV(radial, Cos(theta)), ScaleV(tangent, Sin(theta)))
        midXYZ = AddV(ringCenter, ScaleV(u, rMid))
        planMid(i) = midXYZ
        planU(i) = u
        If Not FindPatch(innerIDs, innerPolar, nIn, theta, rIn, diameter / 2#, occupied, planned, testNodes, why) Then GoTo Rejected
        planIn(i) = testNodes
        stage = "Planning glue " & CStr(i + 1) & ": outer footprint"
        If Not FindPatch(outerIDs, outerPolar, nOut, theta, rOut, diameter / 2#, occupied, planned, testNodes, why) Then GoTo Rejected
        planOut(i) = testNodes
        rc = App.feAppMessage(FCM_NORMAL, "Glue " & CStr(i + 1) & ": center=" & VecText(midXYZ) & "; inner=" & CStr(UBound(planIn(i)) + 1) & "; outer=" & CStr(UBound(planOut(i)) + 1) & "; local X=" & VecText(ScaleV(u, -1#)))
    Next i
    rc = App.feAppMessage(FCM_NORMAL, "PREVIEW OK: " & CStr(2 * n) & " nodes, " & CStr(2 * n) & " RBE2, " & CStr(n) & " CBUSH, " & CStr(n) & " coordinate systems.")
    msg = "Create " & CStr(n) & " zero-length CBUSH connections?" & vbCrLf & _
        "Surface order: " & orderText & vbCrLf & _
        "Inner: " & FamilyText(kindIn) & "; DOF " & DofText(dofIn) & vbCrLf & _
        "  CAD R=" & CStr(cadIn) & "; offset=" & CStr(offIn) & vbCrLf & _
        "Outer: " & FamilyText(kindOut) & "; DOF " & DofText(dofOut) & vbCrLf & _
        "  CAD R=" & CStr(cadOut) & "; offset=" & CStr(offOut) & vbCrLf & _
        "Physical inner diameter: " & CStr(2# * rIn) & vbCrLf & _
        "Physical outer diameter: " & CStr(2# * rOut) & vbCrLf & _
        "Physical gap: " & CStr(rOut - rIn) & vbCrLf & _
        "CBUSH radius: " & CStr(rMid) & vbCrLf & _
        "Glue diameter: " & CStr(diameter) & vbCrLf & _
        "K1: inward, K2: negative circumferential tangent, K3: axis." & vbCrLf & _
        "Check Messages for all positions and node counts first." & vbCrLf & _
        "Test on a saved COPY. No merges allowed."
    If MsgBox(msg, vbYesNo Or vbQuestion Or vbDefaultButton2, "Preview - create connections?") <> vbYes Then Exit Sub

    creating = True
    For i = 0 To n - 1
        stage = "Glue " & CStr(i + 1) & ": coordinate system"
        midXYZ = planMid(i)
        u = planU(i)
        xPoint = AddV(midXYZ, ScaleV(u, -1#))
        yPoint = AddV(midXYZ, ScaleV(CrossV(axis, u), -1#))
        Set cs = App.feCSys
        cs.Type = 0
        cs.defCSys = 0
        cs.title = "Glue_ZeroCBUSH_" & CStr(i + 1)
        If cs.XYPoints(midXYZ, xPoint, yPoint) <> FE_OK Then GoTo WriteFailed
        cid = cs.NextEmptyID
        If cid <= 2 Then GoTo WriteFailed
        If cs.Put(cid) <> FE_OK Then GoTo WriteFailed
        cCreated = cCreated + 1
        rc = App.feAppMessage(FCM_NORMAL, "Created CSys " & CStr(cid))
        ' Verify that FEMAP really stored the requested axes.
        checkA = MakeV(1#, 0#, 0#)
        If App.feCoordTransform(cid, checkA, 0, checkB) <> FE_OK Then GoTo WriteFailed
        If LengthOf(SubV(checkB, xPoint)) > 0.000001 Then GoTo WriteFailed
        checkA = MakeV(0#, 1#, 0#)
        If App.feCoordTransform(cid, checkA, 0, checkB) <> FE_OK Then GoTo WriteFailed
        If LengthOf(SubV(checkB, yPoint)) > 0.000001 Then GoTo WriteFailed

        stage = "Glue " & CStr(i + 1) & ": inner center node"
        nodeA = CreateCenter(App, midXYZ)
        If nodeA <= 0 Then GoTo WriteFailed
        nCreated = nCreated + 1
        rc = App.feAppMessage(FCM_NORMAL, "Created inner center node " & CStr(nodeA))
        stage = "Glue " & CStr(i + 1) & ": outer center node"
        nodeB = CreateCenter(App, midXYZ)
        If nodeB <= 0 Or nodeB = nodeA Then GoTo WriteFailed
        nCreated = nCreated + 1
        rc = App.feAppMessage(FCM_NORMAL, "Created outer center node " & CStr(nodeB))
        If App.feCoordOnNode(nodeA, checkA) <> FE_OK Then GoTo WriteFailed
        If App.feCoordOnNode(nodeB, checkB) <> FE_OK Then GoTo WriteFailed
        If LengthOf(SubV(checkA, checkB)) > 0.000000001 Then GoTo WriteFailed
        If LengthOf(SubV(checkA, midXYZ)) > 0.000001 Then GoTo WriteFailed
        stage = "Glue " & CStr(i + 1) & ": inner RBE2"
        testNodes = planIn(i)
        eid = CreateRBE2(App, nodeA, testNodes, dofIn)
        If eid <= 0 Then GoTo WriteFailed
        eCreated = eCreated + 1
        rc = App.feAppMessage(FCM_NORMAL, "Created inner RBE2 " & CStr(eid))
        If Not CheckRBE2(App, eid, nodeA, testNodes, dofIn) Then GoTo WriteFailed
        stage = "Glue " & CStr(i + 1) & ": outer RBE2"
        testNodes = planOut(i)
        eid = CreateRBE2(App, nodeB, testNodes, dofOut)
        If eid <= 0 Then GoTo WriteFailed
        eCreated = eCreated + 1
        rc = App.feAppMessage(FCM_NORMAL, "Created outer RBE2 " & CStr(eid))
        If Not CheckRBE2(App, eid, nodeB, testNodes, dofOut) Then GoTo WriteFailed

        stage = "Glue " & CStr(i + 1) & ": zero-length CBUSH"
        Set el = App.feElem
        el.Type = 6
        el.topology = 0
        el.propID = pid
        ' Order outer -> inner for consistent local inward axial sign.
        el.node(0) = nodeB
        el.node(1) = nodeA
        el.SpringUsePropCID = False
        el.SpringNoOrient = False
        el.SpringUseCID = True
        el.SpringCID = cid
        el.SpringUsePropLocation = False
        el.SpringUseLocation = True
        el.SpringLocation = 0.5
        eid = el.NextEmptyID
        If eid <= 0 Then GoTo WriteFailed
        If el.Put(eid) <> FE_OK Then GoTo WriteFailed
        eCreated = eCreated + 1
        rc = App.feAppMessage(FCM_NORMAL, "Created CBUSH " & CStr(eid) & " with CID " & CStr(cid))
        If el.Get(eid) <> FE_OK Then GoTo WriteFailed
        If el.propID <> pid Or el.node(0) <> nodeB Or el.node(1) <> nodeA Then GoTo WriteFailed
        If Not CBool(el.SpringUseCID) Or CBool(el.SpringUsePropCID) Or CBool(el.SpringNoOrient) Or el.SpringCID <> cid Then GoTo WriteFailed
        done = done + 1
    Next i
    rc = App.feViewRegenerate(0)
    rc = App.feAppMessage(FCM_NORMAL, "DONE: " & CStr(done) & " complete zero-length glue connections. Do NOT merge coincident nodes.")
    MsgBox CStr(done) & " glue connections created." & vbCrLf & _
        "Check RBE2 masks, CBUSH Orientation CSys, and exported RBE2/CBUSH/PBUSH cards." & vbCrLf & _
        "Never merge the coincident center nodes.", vbInformation, "Complete"
    Exit Sub

BadInput:
    MsgBox "Invalid number or glue diameter. No model changes.", vbExclamation
    Exit Sub
Rejected:
    If Len(why) = 0 Then why = "FEMAP API returned a failure."
    rc = App.feAppMessage(FCM_NORMAL, "STOP: " & stage & " - " & why)
    MsgBox stage & vbCrLf & why & vbCrLf & "No model changes.", vbExclamation, "Preview stopped"
    Exit Sub
WriteFailed:
    why = "FEMAP API failed or readback did not match."
    GoTo ReportError
RuntimeError:
    why = "Error " & CStr(Err.Number) & ": " & Err.Description
ReportError:
    On Error Resume Next
    rc = App.feAppMessage(FCM_NORMAL, "STOP: " & stage & " - " & why)
    If creating Then
        MsgBox stage & vbCrLf & why & vbCrLf & _
            "Partial new entities may remain. Fully completed glues: " & CStr(done) & vbCrLf & _
            "Use the saved model copy before retrying; see Messages for created IDs.", vbExclamation, "Creation stopped"
    Else
        MsgBox stage & vbCrLf & why & vbCrLf & "No model changes.", vbExclamation
    End If
End Sub

' Preserve original side labels for diagnostics and final confirmation.
Function SurfaceIDs(ss As femap.Set) As String
    Dim rc As Long, sid As Long, s As String
    rc = ss.Reset
    sid = ss.Next
    Do While sid > 0
        If Len(s) > 0 Then s = s & ", "
        s = s & CStr(sid)
        sid = ss.Next
    Loop
    SurfaceIDs = s
End Function

' Collect actual Solid face or Plate connectivity; validate CAD cylinder axis/radius.
Function CollectSide(App As femap.model, faces As femap.Set, axisBase As Variant, axis As Variant, ids As Variant, xyz As Variant, count As Long, radius As Double, family As Long, why As String) As Boolean
    Dim sf As femap.Surface, el As femap.Elem, nd As femap.Node, nodes As femap.Set, plateNodes As femap.Set
    Set sf = App.feSurface
    Set el = App.feElem
    Set nd = App.feNode
    Set nodes = App.feSet
    Set plateNodes = App.feSet
    Dim sid As Long, rc As Long, nf As Long, j As Long, k As Long, nid As Long
    Dim ef As Variant, fi As Variant, fn As Variant, good As Variant
    Dim b As Variant, a As Variant, diff As Variant, point As Variant, projected As Variant, v As Variant
    Dim r As Double, tol As Double, stepF As Long, f As Long, nsample As Long
    Dim rawR As Double, rawMin As Double, rawMax As Double, cadMin As Double, cadMax As Double
    Dim rawCount As Long, surfaceCount As Long, axisOffset As Double
    Dim elementFamily As Long, expected As Long, sampleLast As Long, q As Long
    Dim plateArray() As Long, uniqueFace As Object
    family = 0
    Set uniqueFace = CreateObject("Scripting.Dictionary")
    rc = faces.Reset
    sid = faces.Next
    Do While sid > 0
        why = "Surface " & CStr(sid)
        If App.feVectorAxisOfSurface(sid, b, a) <> FE_OK Then
            why = why & ": not an extractable revolved surface."
            Exit Function
        End If
        If LengthOf(a) < 0.000000001 Then Exit Function
        a = ScaleV(a, 1# / LengthOf(a))
        diff = SubV(b, axisBase)
        diff = SubV(diff, ScaleV(axis, DotV(diff, axis)))
        axisOffset = LengthOf(diff)
        rc = App.feAppMessage(FCM_NORMAL, "Surface " & CStr(sid) & " axis base=" & VecText(b) & "; direction=" & VecText(a) & "; axis offset=" & CStr(axisOffset))
        If Abs(DotV(a, axis)) < 0.99999999 Or axisOffset > 0.00001 * (1# + radius) Then
            why = why & ": cylinder axes are not concentric."
            Exit Function
        End If
        If sf.Get(sid) <> FE_OK Then Exit Function
        nf = 0
        rc = sf.ElementFaces(True, True, False, nf, ef, fi)
        If rc <> FE_OK Or nf < 1 Then
            why = why & ": no associated Solid or Plate mesh faces."
            Exit Function
        End If
        rc = App.feAppMessage(FCM_NORMAL, why & ": " & CStr(nf) & " candidate element faces")
        rawMin = 1.0E+30
        rawMax = 0#
        cadMin = 1.0E+30
        cadMax = 0#
        rawCount = 0
        surfaceCount = 0
        stepF = nf \ 12
        If stepF < 1 Then stepF = 1
        For f = 0 To nf - 1
            If el.Get(CLng(ef(f))) <> FE_OK Then Exit Function
            elementFamily = 0
            If el.Type = FET_L_SOLID Or el.Type = FET_P_SOLID Then
                elementFamily = 1
            ElseIf el.Type = FET_L_PLATE Or el.Type = FET_P_PLATE Then
                elementFamily = 2
            Else
                why = "Unsupported element type " & CStr(el.Type) & " on Surface " & CStr(sid) & ". Select standard Solid or Plate only."
                Exit Function
            End If
            If family = 0 Then family = elementFamily
            If family <> elementFamily Then
                why = "Mixed Solid and Plate on ONE side. Select one element family per side."
                Exit Function
            End If
            If elementFamily = 1 Then
                If el.GetFaceNodes(CLng(fi(f)), fn) <> FE_OK Then Exit Function
                sampleLast = LBound(fn) + 3
                If sampleLast > UBound(fn) Then sampleLast = UBound(fn)
            Else
                Select Case el.topology
                    Case 2: expected = 3
                    Case 3: expected = 6
                    Case 4: expected = 4
                    Case 5: expected = 8
                    Case Else
                        why = "Unsupported Plate topology at element " & CStr(ef(f))
                        Exit Function
                End Select
                rc = plateNodes.Clear
                rc = plateNodes.AddRule(CLng(ef(f)), FGD_NODE_ONELEM)
                If rc <> FE_OK Or plateNodes.Count <> expected Then
                    why = "Invalid/incomplete Plate connectivity at element " & CStr(ef(f)) & "; expected " & CStr(expected) & " unique nodes."
                    Exit Function
                End If
                ReDim plateArray(0 To expected - 1)
                rc = plateNodes.Reset
                nid = plateNodes.Next
                q = 0
                Do While nid > 0
                    If q >= expected Then Exit Function
                    plateArray(q) = nid
                    q = q + 1
                    nid = plateNodes.Next
                Loop
                If q <> expected Then Exit Function
                fn = plateArray
                ' On sampled Plate elements check all actual nodes, including midsides.
                sampleLast = UBound(fn)
            End If
            uniqueFace.RemoveAll
            For j = LBound(fn) To UBound(fn)
                nid = CLng(fn(j))
                If nid > 0 Then
                    If Not uniqueFace.Exists(CStr(nid)) Then
                        uniqueFace.Add CStr(nid), True
                        rc = nodes.Add(nid)
                    End If
                End If
            Next j
            If uniqueFace.Count < 3 Then
                why = "Invalid attachment face at element " & CStr(ef(f))
                Exit Function
            End If
            ' Obtain actual CAD radius from projected mesh coordinates, not facet centroids.
            If f Mod stepF = 0 Or f = nf - 1 Then
                For k = LBound(fn) To sampleLast
                    nid = CLng(fn(k))
                    If nid > 0 Then
                        If App.feCoordOnNode(nid, point) <> FE_OK Then Exit Function
                        If elementFamily = 2 Or k - LBound(fn) < 3 Then
                            v = SubV(point, axisBase)
                            v = SubV(v, ScaleV(axis, DotV(v, axis)))
                            rawR = LengthOf(v)
                            If rawR < rawMin Then rawMin = rawR
                            If rawR > rawMax Then rawMax = rawR
                            rawCount = rawCount + 1
                        End If
                        If App.feCoordOntoSurface(sid, point, projected) <> FE_OK Then Exit Function
                        v = SubV(projected, axisBase)
                        v = SubV(v, ScaleV(axis, DotV(v, axis)))
                        r = LengthOf(v)
                        If r <= 0.000000001 Then Exit Function
                        If r < cadMin Then cadMin = r
                        If r > cadMax Then cadMax = r
                        surfaceCount = surfaceCount + 1
                        If nsample = 0 Then radius = r
                        tol = 0.00001 * (1# + radius)
                        If Abs(r - radius) > tol Then
                            rc = App.feAppMessage(FCM_NORMAL, "RADIUS MISMATCH: Surface " & CStr(sid) & "; expected=" & CStr(radius) & "; projected=" & CStr(r) & "; sample node=" & CStr(nid))
                            rc = App.feAppMessage(FCM_NORMAL, "Current Surface CAD samples min/max=" & CStr(cadMin) & " / " & CStr(cadMax))
                            If rawCount > 0 Then rc = App.feAppMessage(FCM_NORMAL, "Current Surface mesh corner radii min/max=" & CStr(rawMin) & " / " & CStr(rawMax))
                            why = why & ": sampled CAD radii vary. Select cylindrical faces of one radius only."
                            Exit Function
                        End If
                        nsample = nsample + 1
                    End If
                Next k
            End If
        Next f
        If surfaceCount > 0 Then rc = App.feAppMessage(FCM_NORMAL, "Surface " & CStr(sid) & " CAD projected radius min/max=" & CStr(cadMin) & " / " & CStr(cadMax))
        If rawCount > 0 Then rc = App.feAppMessage(FCM_NORMAL, "Surface " & CStr(sid) & " mesh corner radius min/max=" & CStr(rawMin) & " / " & CStr(rawMax))
        If surfaceCount > 0 And rawCount > 0 Then
            If Abs(cadMax - rawMax) > 0.00001 * (1# + radius) Then
                rc = App.feAppMessage(FCM_NORMAL, "WARNING: CAD projection and mesh corner radii differ. Verify selected Surface and mesh association before creating.")
            End If
        End If
        sid = faces.Next
    Loop
    count = nodes.Count
    If count < 3 Or nsample = 0 Or family = 0 Then Exit Function
    rc = nd.GetCoordArray2(nodes.ID, count, ids, good, xyz)
    If rc <> FE_OK Or count < 3 Then Exit Function
    For j = 0 To count - 1
        If Not CBool(good(j)) Then Exit Function
    Next j
    why = ""
    CollectSide = True
End Function

Function FamilyText(family As Long) As String
    Select Case family
        Case 1: FamilyText = "Solid"
        Case 2: FamilyText = "Plate"
        Case Else: FamilyText = "Unknown"
    End Select
End Function

Function DofText(maskCount As Long) As String
    If maskCount = 6 Then
        DofText = "123456"
    Else
        DofText = "123"
    End If
End Function

' Use CAD as reference for physical glue location. Offset is explicitly supplied.
' Never infer thickness sign or property/element offset from shell normal.
Function ConfigureSide(sideName As String, family As Long, cadRadius As Double, maskCount As Long, radialOffset As Double) As Boolean
    Dim answer As String, choice As Long
    ConfigureSide = False
    maskCount = 3
    radialOffset = 0#
    If family = 1 Then
        ConfigureSide = True
        Exit Function
    End If
    If family <> 2 Then Exit Function
    choice = MsgBox("Side " & sideName & " is Plate." & vbCrLf & _
        "Yes = RBE2 123 (translations, recommended starting point)." & vbCrLf & _
        "No = RBE2 123456 (also constrain shell rotations)." & vbCrLf & _
        "Cancel = stop. 123456 may artificially stiffen the patch.", _
        vbYesNoCancel Or vbQuestion Or vbDefaultButton1, "Plate RBE2 DOFs")
    If choice = vbCancel Then Exit Function
    If choice = vbNo Then maskCount = 6
    Do
        answer = InputBox("Side " & sideName & " Plate CAD radius: " & CStr(cadRadius) & vbCrLf & _
            "Enter SIGNED radial offset from selected CAD surface to physical glue face." & vbCrLf & _
            "+ outward (larger R); - inward (smaller R). Model length units." & vbCrLf & _
            "0 if CAD is the physical face or reference-face approximation is intended." & vbCrLf & _
            "For true midsurface with no extra offset, use +t/2 or -t/2 (numeric)." & vbCrLf & _
            "Include actual thickness/reference offsets yourself; no auto correction.", _
            "Plate physical glue face", "0")
        If Len(Trim$(answer)) = 0 Then Exit Function
        If IsNumeric(answer) Then
            radialOffset = CDbl(answer)
            If cadRadius + radialOffset > 0# Then Exit Do
        End If
        MsgBox "Enter numeric offset giving a positive physical glue radius.", vbExclamation
    Loop
    ConfigureSide = True
End Function

' Conservative: reject any patch using an already connected rigid node.
Function ExistingRigidNodes(App As femap.model, occupied As Object, why As String) As Boolean
    Dim rig As femap.Set, ns As femap.Set
    Set rig = App.feSet
    Set ns = App.feSet
    Dim rc As Long, eid As Long, nid As Long, key As String
    rc = rig.AddRule(29, FGD_ELEM_BYTYPE)
    If rc <> FE_OK And rig.Count > 0 Then
        why = "Unable to read existing rigid elements."
        Exit Function
    End If
    rc = rig.Reset
    eid = rig.Next
    Do While eid > 0
        rc = ns.Clear
        rc = ns.AddRule(eid, FGD_NODE_ONELEM)
        If rc <> FE_OK Or ns.Count = 0 Then
            why = "Unable to read existing rigid " & CStr(eid)
            Exit Function
        End If
        rc = ns.Reset
        nid = ns.Next
        Do While nid > 0
            key = CStr(nid)
            If Not occupied.Exists(key) Then occupied.Add key, eid
            nid = ns.Next
        Loop
        eid = rig.Next
    Loop
    ExistingRigidNodes = True
End Function

' Store [angle, relative axial height] once for each surface node.
Function PolarCache(xyz As Variant, n As Long, center As Variant, axis As Variant, u As Variant, t As Variant) As Variant
    Dim v() As Double, j As Long, x As Double, y As Double, z As Double
    Dim cc As Double, ss As Double
    ReDim v(0 To 2 * n - 1)
    For j = 0 To n - 1
        x = CDbl(xyz(3 * j)) - CDbl(center(0))
        y = CDbl(xyz(3 * j + 1)) - CDbl(center(1))
        z = CDbl(xyz(3 * j + 2)) - CDbl(center(2))
        cc = x * CDbl(u(0)) + y * CDbl(u(1)) + z * CDbl(u(2))
        ss = x * CDbl(t(0)) + y * CDbl(t(1)) + z * CDbl(t(2))
        v(2 * j) = Atn2(ss, cc)
        v(2 * j + 1) = x * CDbl(axis(0)) + y * CDbl(axis(1)) + z * CDbl(axis(2))
    Next j
    PolarCache = v
End Function

' Circular footprint on developed cylindrical surface: (R*deltaAngle)^2 + dz^2.
' Require at least three nodes, nondegenerate area, and points around the center.
' No nearest-node fallback that silently changes the requested glue footprint.
Function FindPatch(ids As Variant, polar As Variant, n As Long, theta As Double, r As Double, rad As Double, occupied As Object, planned As Object, result As Variant, why As String) As Boolean
    Dim j As Long, m As Long, k As Long
    Dim zz As Double, dd As Double, angle As Double, lim As Double
    Dim aa As Double, bb As Double, area2 As Double, tol As Double
    Dim dx() As Double, dy() As Double, chosen() As Long, angles() As Double
    Dim key As String, p As Long, minAngle As Double, gapAngle As Double, maxGap As Double
    lim = rad * rad
    ReDim chosen(0 To n - 1)
    ReDim dx(0 To n - 1)
    ReDim dy(0 To n - 1)
    ReDim angles(0 To n - 1)
    For j = 0 To n - 1
        zz = CDbl(polar(2 * j + 1))
        If Abs(zz) <= rad Then
            angle = CDbl(polar(2 * j)) - theta
            Do While angle < -PI
                angle = angle + 2# * PI
            Loop
            Do While angle > PI
                angle = angle - 2# * PI
            Loop
            dd = r * angle
            If dd * dd + zz * zz <= lim * (1# + 0.00000001) Then
                key = CStr(ids(j))
                If occupied.Exists(key) Then
                    why = "Footprint overlaps an existing rigid at node " & key & "."
                    Exit Function
                End If
                If planned.Exists(key) Then
                    why = "Footprint shares node " & key & " with another planned RBE2."
                    Exit Function
                End If
                chosen(m) = CLng(ids(j))
                dx(m) = dd
                dy(m) = zz
                m = m + 1
            End If
        End If
    Next j
    If m < 3 Then
        why = "Only " & CStr(m) & " surface nodes in glue diameter. Refine mesh or check diameter/height."
        Exit Function
    End If
    tol = 0.00000001 * lim
    ' Non-collinear dependent nodes are needed to transfer all 6 center DOFs.
    k = 1
    dd = 0#
    For j = 1 To m - 1
        aa = (dx(j) - dx(0)) ^ 2 + (dy(j) - dy(0)) ^ 2
        If aa > dd Then
            k = j
            dd = aa
        End If
    Next j
    area2 = 0#
    For j = 1 To m - 1
        aa = Abs((dx(k) - dx(0)) * (dy(j) - dy(0)) - (dy(k) - dy(0)) * (dx(j) - dx(0)))
        If aa > area2 Then area2 = aa
    Next j
    If area2 <= tol Then
        why = "Footprint nodes are collinear or degenerate. Refine mesh."
        Exit Function
    End If
    ' Center must lie within the patch's developed-surface convex hull.
    p = 0
    For j = 0 To m - 1
        If dx(j) * dx(j) + dy(j) * dy(j) > tol Then
            angles(p) = Atn2(dy(j), dx(j))
            p = p + 1
        End If
    Next j
    If p < 3 Then
        why = "Not enough nodes around the glue center. Refine mesh."
        Exit Function
    End If
    ' Insertion sort is cheap for small glue footprints.
    For j = 1 To p - 1
        angle = angles(j)
        k = j - 1
        Do While k >= 0
            If angles(k) <= angle Then Exit Do
            angles(k + 1) = angles(k)
            k = k - 1
        Loop
        angles(k + 1) = angle
    Next j
    maxGap = angles(0) + 2# * PI - angles(p - 1)
    For j = 1 To p - 1
        gapAngle = angles(j) - angles(j - 1)
        If gapAngle > maxGap Then maxGap = gapAngle
    Next j
    If maxGap >= PI - 0.00000001 Then
        why = "Nodes do not surround the glue center. Check axial row/selected surfaces or refine mesh."
        Exit Function
    End If
    ReDim Preserve chosen(0 To m - 1)
    For j = 0 To m - 1
        planned.Add CStr(chosen(j)), True
    Next j
    result = chosen
    why = ""
    FindPatch = True
End Function

Function CreateCenter(App As femap.model, xyz As Variant) As Long
    Dim nd As femap.Node, nid As Long
    Set nd = App.feNode
    nd.x = CDbl(xyz(0))
    nd.y = CDbl(xyz(1))
    nd.z = CDbl(xyz(2))
    nid = nd.NextEmptyID
    If nid <= 0 Then Exit Function
    If nd.Put(nid) <> FE_OK Then Exit Function
    CreateCenter = nid
End Function

Function CreateRBE2(App As femap.model, center As Long, nodes As Variant, maskCount As Long) As Long
    Dim el As femap.Elem, n As Long, i As Long, eid As Long
    Dim faces() As Long, weights() As Double, dofs() As Long
    Dim vf As Variant, vw As Variant, vd As Variant
    Set el = App.feElem
    n = UBound(nodes) + 1
    If n < 3 Then Exit Function
    If maskCount <> 3 And maskCount <> 6 Then Exit Function
    ReDim faces(0 To n - 1)
    ReDim weights(0 To n - 1)
    ReDim dofs(0 To 6 * n - 1)
    ' Standard RBE2 uses release(0,0..5) for the common DOF mask;
    ' individual interpolation masks/weights are unused (zero).
    el.Type = 29
    el.topology = 13
    el.RigidInterpolate = False
    el.node(0) = center
    For i = 0 To 5
        el.release(0, i) = (i < maskCount)
    Next i
    vf = faces
    vw = weights
    vd = dofs
    If el.PutNodeList(0, n, nodes, vf, vw, vd) <> FE_OK Then Exit Function
    eid = el.NextEmptyID
    If eid <= 0 Then Exit Function
    If el.Put(eid) <> FE_OK Then Exit Function
    CreateRBE2 = eid
End Function

Function CheckRBE2(App As femap.model, eid As Long, center As Long, expected As Variant, maskCount As Long) As Boolean
    Dim el As femap.Elem, n As Long, j As Long, found As Object, key As String
    Dim actual As Variant, f As Variant, w As Variant, d As Variant
    Set el = App.feElem
    If el.Get(eid) <> FE_OK Then Exit Function
    If el.Type <> 29 Or el.topology <> 13 Or CBool(el.RigidInterpolate) Then Exit Function
    If el.node(0) <> center Then Exit Function
    For j = 0 To 5
        If CBool(el.release(0, j)) <> (j < maskCount) Then Exit Function
    Next j
    If el.GetNodeList(0, n, actual, f, w, d) <> FE_OK Then Exit Function
    If n <> UBound(expected) + 1 Then Exit Function
    Set found = CreateObject("Scripting.Dictionary")
    For j = 0 To n - 1
        key = CStr(actual(j))
        If found.Exists(key) Then Exit Function
        found.Add key, True
    Next j
    For j = 0 To n - 1
        If Not found.Exists(CStr(expected(j))) Then Exit Function
    Next j
    CheckRBE2 = True
End Function

Function MakeV(x As Double, y As Double, z As Double) As Variant
    Dim a(0 To 2) As Double
    a(0) = x
    a(1) = y
    a(2) = z
    MakeV = a
End Function

Function AddV(a As Variant, b As Variant) As Variant
    AddV = MakeV(CDbl(a(0)) + CDbl(b(0)), CDbl(a(1)) + CDbl(b(1)), CDbl(a(2)) + CDbl(b(2)))
End Function

Function SubV(a As Variant, b As Variant) As Variant
    SubV = MakeV(CDbl(a(0)) - CDbl(b(0)), CDbl(a(1)) - CDbl(b(1)), CDbl(a(2)) - CDbl(b(2)))
End Function

Function ScaleV(a As Variant, s As Double) As Variant
    ScaleV = MakeV(CDbl(a(0)) * s, CDbl(a(1)) * s, CDbl(a(2)) * s)
End Function

Function DotV(a As Variant, b As Variant) As Double
    DotV = CDbl(a(0)) * CDbl(b(0)) + CDbl(a(1)) * CDbl(b(1)) + CDbl(a(2)) * CDbl(b(2))
End Function

Function CrossV(a As Variant, b As Variant) As Variant
    CrossV = MakeV(CDbl(a(1)) * CDbl(b(2)) - CDbl(a(2)) * CDbl(b(1)), CDbl(a(2)) * CDbl(b(0)) - CDbl(a(0)) * CDbl(b(2)), CDbl(a(0)) * CDbl(b(1)) - CDbl(a(1)) * CDbl(b(0)))
End Function

Function LengthOf(a As Variant) As Double
    LengthOf = Sqr(DotV(a, a))
End Function

Function Atn2(y As Double, x As Double) As Double
    If x > 0# Then
        Atn2 = Atn(y / x)
    ElseIf x < 0# Then
        If y >= 0# Then
            Atn2 = Atn(y / x) + PI
        Else
            Atn2 = Atn(y / x) - PI
        End If
    ElseIf y > 0# Then
        Atn2 = PI / 2#
    ElseIf y < 0# Then
        Atn2 = -PI / 2#
    Else
        Atn2 = 0#
    End If
End Function

Function VecText(a As Variant) As String
    VecText = "(" & Format(CDbl(a(0)), "0.000000") & ", " & Format(CDbl(a(1)), "0.000000") & ", " & Format(CDbl(a(2)), "0.000000") & ")"
End Function
