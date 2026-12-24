Attribute VB_Name = "modGGZ80"
Option Explicit

'//////////////////////////////////////////////////////////////////////////////
' Zilog Z80 CPU core for GX4KEmuVB6.
' Algorithmic port of the MIT-licensed superzazu/z80 C core (see NOTICE.md),
' extended with the instruction timing / interrupt behaviour needed by the
' Amstrad GX4000. Flags live in gZ80F using the real Z80 bit layout.
'//////////////////////////////////////////////////////////////////////////////

Public gZ80Cyc             As Long
Public gZ80PC              As Long
Public gZ80SP              As Long
Public gZ80IX              As Long
Public gZ80IY              As Long
Public gZ80WZ              As Long
Public gZ80A               As Long
Public gZ80B               As Long
Public gZ80C               As Long
Public gZ80D               As Long
Public gZ80E               As Long
Public gZ80H               As Long
Public gZ80L               As Long
Public gZ80F               As Long
Public gZ80A2              As Long
Public gZ80B2              As Long
Public gZ80C2              As Long
Public gZ80D2              As Long
Public gZ80E2              As Long
Public gZ80H2              As Long
Public gZ80L2              As Long
Public gZ80F2              As Long
Public gZ80I               As Long
Public gZ80R               As Long
Public gZ80IffDelay        As Long
Public gZ80IM              As Long
Public gZ80IntData         As Long
Public gZ80Iff1            As Boolean
Public gZ80Iff2            As Boolean
Public gZ80Halted          As Boolean
Public gZ80IntPending      As Boolean
Public gZ80NmiPending      As Boolean
Private gParity(0 To 255)  As Long
Private gCyc00(0 To 255)   As Long
Private gCycED(0 To 255)   As Long
Private gCycDDFD(0 To 255) As Long
Private gTablesReady       As Boolean

'//////////////////////////////////////////////////////////////////////////////
' Initialisation
'//////////////////////////////////////////////////////////////////////////////

'================================================
' Z80_InitTables
'================================================
Public Sub Z80_InitTables()
    Dim i As Long
    Dim v As Long
    If gTablesReady Then Exit Sub
    For i = 0 To 255
        v = i
        v = v - ((v \ 2) And &H55&)
        v = (v And &H33&) + ((v \ 4) And &H33&)
        v = (v + (v \ 16)) And &HF&
        If (v And 1) = 0 Then gParity(i) = 4 Else gParity(i) = 0
    Next i
    LoadTable gCyc00, "4,10,7,6,4,4,7,4,4,11,7,6,4,4,7,4,8,10,7,6,4,4,7,4,12,11,7,6,4,4,7,4,7,10,16,6,4,4,7,4,7,11,16,6,4,4,7,4,7,10,13,6,11,11,10,4,7,11,13,6,4,4,7,4,4,4,4,4,4,4,7,4,4,4,4,4,4,4,7,4,4,4,4,4,4,4,7,4,4,4,4,4,4,4,7,4,4,4,4,4,4,4,7,4,4,4,4,4,4,4,7,4,7,7,7,7,7,7,4,7,4,4,4,4,4,4,7,4,4,4,4,4,4,4,7,4,4,4,4,4,4,4,7,4,4,4,4,4,4,4,7,4,4,4,4,4,4,4,7,4,4,4,4,4,4,4,7,4,4,4,4,4,4,4,7,4,4,4,4,4,4,4,7,4,4,4,4,4,4,4,7,4,5,10,10,10,10,11,7,11,5,10,10,0,10,17,7,11,5,10,10,11,10,11,7,11,5,4,10,11,10,0,7,11,5,10,10,19,10,11,7,11,5,4,10,4,10,0,7,11,5,10,10,4,10,11,7,11,5,6,10,4,10,0,7,11"
    LoadTable gCycED, "8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,12,12,15,20,8,14,8,9,12,12,15,20,8,14,8,9,12,12,15,20,8,14,8,9,12,12,15,20,8,14,8,9,12,12,15,20,8,14,8,18,12,12,15,20,8,14,8,18,12,12,15,20,8,14,8,8,12,12,15,20,8,14,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,16,16,16,16,8,8,8,8,16,16,16,16,8,8,8,8,16,16,16,16,8,8,8,8,16,16,16,16,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8,8"
    LoadTable gCycDDFD, "4,4,4,4,4,4,4,4,4,15,4,4,4,4,4,4,4,4,4,4,4,4,4,4,4,15,4,4,4,4,4,4,4,14,20,10,8,8,11,4,4,15,20,10,8,8,11,4,4,4,4,4,23,23,19,4,4,15,4,4,4,4,4,4,4,4,4,4,8,8,19,4,4,4,4,4,8,8,19,4,4,4,4,4,8,8,19,4,4,4,4,4,8,8,19,4,8,8,8,8,8,8,19,8,8,8,8,8,8,8,19,8,19,19,19,19,19,19,4,19,4,4,4,4,8,8,19,4,4,4,4,4,8,8,19,4,4,4,4,4,8,8,19,4,4,4,4,4,8,8,19,4,4,4,4,4,8,8,19,4,4,4,4,4,8,8,19,4,4,4,4,4,8,8,19,4,4,4,4,4,8,8,19,4,4,4,4,4,8,8,19,4,4,4,4,4,4,4,4,4,4,4,4,0,4,4,4,4,4,4,4,4,4,4,4,4,4,4,4,4,4,4,4,4,4,14,4,23,4,15,4,4,4,8,4,4,4,4,4,4,4,4,4,4,4,4,4,4,4,10,4,4,4,4,4,4"
    gTablesReady = True
End Sub

'================================================
' LoadTable
'================================================
Private Sub LoadTable(ByRef arr() As Long, ByVal s As String)
    Dim parts() As String
    Dim i       As Long
    parts = Split(s, ",")
    For i = 0 To 255
        arr(i) = CLng(parts(i))
    Next i
End Sub

'================================================
' Z80_Reset
'================================================
Public Sub Z80_Reset()
    Z80_InitTables
    gZ80Cyc = 0
    gZ80PC = 0
    gZ80SP = &HFFFF&
    gZ80IX = 0
    gZ80IY = 0
    gZ80WZ = 0
    gZ80A = &HFF&
    gZ80B = 0: gZ80C = 0: gZ80D = 0: gZ80E = 0: gZ80H = 0: gZ80L = 0
    gZ80F = &HFF&
    gZ80A2 = 0: gZ80B2 = 0: gZ80C2 = 0: gZ80D2 = 0
    gZ80E2 = 0: gZ80H2 = 0: gZ80L2 = 0: gZ80F2 = 0
    gZ80I = 0: gZ80R = 0
    gZ80IffDelay = 0: gZ80IM = 0: gZ80IntData = 0
    gZ80Iff1 = False: gZ80Iff2 = False: gZ80Halted = False
    gZ80IntPending = False: gZ80NmiPending = False
End Sub

'================================================
' Z80_GenNMI
'================================================
Public Sub Z80_GenNMI()
    gZ80NmiPending = True
End Sub

'================================================
' Z80_GenINT
'================================================
Public Sub Z80_GenINT(ByVal data As Long)
    gZ80IntPending = True
    gZ80IntData = data And &HFF&
End Sub

'//////////////////////////////////////////////////////////////////////////////
' Register helpers
'//////////////////////////////////////////////////////////////////////////////

'================================================
' GetBC
'================================================
Private Function GetBC() As Long
    GetBC = (gZ80B * 256) Or gZ80C
End Function

'================================================
' GetDE
'================================================
Private Function GetDE() As Long
    GetDE = (gZ80D * 256) Or gZ80E
End Function

'================================================
' GetHL
'================================================
Private Function GetHL() As Long
    GetHL = (gZ80H * 256) Or gZ80L
End Function

'================================================
' SetBC
'================================================
Private Sub SetBC(ByVal v As Long)
    v = v And &HFFFF&
    gZ80B = v \ 256
    gZ80C = v And &HFF&
End Sub

'================================================
' SetDE
'================================================
Private Sub SetDE(ByVal v As Long)
    v = v And &HFFFF&
    gZ80D = v \ 256
    gZ80E = v And &HFF&
End Sub

'================================================
' SetHL
'================================================
Private Sub SetHL(ByVal v As Long)
    v = v And &HFFFF&
    gZ80H = v \ 256
    gZ80L = v And &HFF&
End Sub

'================================================
' IncR
'================================================
Private Sub IncR()
    gZ80R = (gZ80R And &H80&) Or ((gZ80R + 1) And &H7F&)
End Sub

'================================================
' RB
' Memory and I/O hooks (implemented by the GX4000 machine).  The Z80 memory
' fast path is inlined here to avoid a second function call on every byte.
'================================================
Private Function RB(ByVal addr As Long) As Long
    Dim slot As Long
    Dim off  As Long
    addr = addr And &HFFFF&
    If gCpuTestMode Then
        RB = gTestMem(addr) And &HFF&
        Exit Function
    End If
    slot = addr \ GX_CART_PAGE
    off = addr And &H3FFF&
    If gAsicPageOn And slot = 1 Then
        RB = ASIC_Read(off)
        Exit Function
    End If
    If gGaUpperRom And slot = 3 Then
        RB = GX_CartReadPage(gAsicUpperPage, off)
        Exit Function
    End If
    If gGaLowerRom And slot = gAsicCartSlot Then
        RB = GX_CartReadPage(gAsicCartPage, off)
        Exit Function
    End If
    RB = gRam(addr) And &HFF&
End Function

'================================================
' WB
'================================================
Private Sub WB(ByVal addr As Long, ByVal v As Long)
    addr = addr And &HFFFF&
    v = v And &HFF&
    If gCpuTestMode Then
        gTestMem(addr) = v
        Exit Sub
    End If
    If gAsicPageOn And (addr And &HC000&) = &H4000& Then
        ASIC_Write addr And &H3FFF&, v
        Exit Sub
    End If
    gRam(addr) = v
End Sub

'================================================
' RW
'================================================
Private Function RW(ByVal addr As Long) As Long
    Dim lo As Long
    Dim hi As Long
    lo = RB(addr)
    hi = RB((addr + 1) And &HFFFF&)
    RW = lo Or (hi * 256)
End Function

'================================================
' WW
'================================================
Private Sub WW(ByVal addr As Long, ByVal v As Long)
    WB addr, v And &HFF&
    WB (addr + 1) And &HFFFF&, (v \ 256) And &HFF&
End Sub

'================================================
' NextB
'================================================
Private Function NextB() As Long
    NextB = RB(gZ80PC)
    gZ80PC = (gZ80PC + 1) And &HFFFF&
End Function

'================================================
' NextW
'================================================
Private Function NextW() As Long
    Dim lo As Long
    Dim hi As Long
    lo = NextB()
    hi = NextB()
    NextW = lo Or (hi * 256)
End Function

'================================================
' PushW
'================================================
Private Sub PushW(ByVal v As Long)
    gZ80SP = (gZ80SP - 2) And &HFFFF&
    WW gZ80SP, v
End Sub

'================================================
' PopW
'================================================
Private Function PopW() As Long
    Dim v As Long
    v = RW(gZ80SP)
    gZ80SP = (gZ80SP + 2) And &HFFFF&
    PopW = v
End Function

'================================================
' JumpTo
'================================================
Private Sub JumpTo(ByVal addr As Long)
    gZ80PC = addr And &HFFFF&
    gZ80WZ = gZ80PC
End Sub

'================================================
' CondJump
'================================================
Private Sub CondJump(ByVal cond As Boolean)
    Dim addr As Long
    addr = NextW()
    If cond Then JumpTo addr
    gZ80WZ = addr
End Sub

'================================================
' CallTo
'================================================
Private Sub CallTo(ByVal addr As Long)
    addr = addr And &HFFFF&
    PushW gZ80PC
    gZ80PC = addr
    gZ80WZ = addr
End Sub

'================================================
' CondCall
'================================================
Private Sub CondCall(ByVal cond As Boolean)
    Dim addr As Long
    addr = NextW()
    If cond Then
        CallTo addr
        gZ80Cyc = gZ80Cyc + 7
    End If
    gZ80WZ = addr
End Sub

'================================================
' RetFrom
'================================================
Private Sub RetFrom()
    gZ80PC = PopW()
    gZ80WZ = gZ80PC
End Sub

'================================================
' CondRet
'================================================
Private Sub CondRet(ByVal cond As Boolean)
    If cond Then
        RetFrom
        gZ80Cyc = gZ80Cyc + 6
    End If
End Sub

'================================================
' JrTo
'================================================
Private Sub JrTo(ByVal d As Long)
    If d >= 128 Then d = d - 256
    gZ80PC = (gZ80PC + d) And &HFFFF&
    gZ80WZ = gZ80PC
End Sub

'================================================
' CondJr
'================================================
Private Sub CondJr(ByVal cond As Boolean)
    Dim d As Long
    d = NextB()
    If cond Then
        JrTo d
        gZ80Cyc = gZ80Cyc + 5
    End If
End Sub

'//////////////////////////////////////////////////////////////////////////////
' ALU helpers
'//////////////////////////////////////////////////////////////////////////////

'================================================
' Add8
'================================================
Private Function Add8(ByVal a As Long, ByVal b As Long, ByVal cy As Long) As Long
    Dim r   As Long
    Dim f   As Long
    Dim sum As Long
    sum = a + b + cy
    r = sum And &HFF&
    f = r And 160
    If r = 0 Then f = f Or 64
    If ((a And 15) + (b And 15) + cy) > 15 Then f = f Or 16
    If (r And 8) <> 0 Then f = f Or 8
    If ((a Xor b Xor &H80&) And (a Xor r) And &H80&) <> 0 Then f = f Or 4
    If sum > 255 Then f = f Or 1
    gZ80F = f
    Add8 = r
End Function

'================================================
' Sub8
'================================================
Private Function Sub8(ByVal a As Long, ByVal b As Long, ByVal cy As Long) As Long
    Dim r As Long
    r = Add8(a, b Xor &HFF&, 1 - cy)
    gZ80F = (gZ80F Xor 17) Or 2
    Sub8 = r
End Function

'================================================
' Add16
'================================================
Private Function Add16(ByVal a As Long, ByVal b As Long, ByVal cy As Long) As Long
    Dim lo As Long
    Dim hi As Long
    Dim c  As Long
    Dim r  As Long
    lo = Add8(a And &HFF&, b And &HFF&, cy)
    c = gZ80F And 1
    hi = Add8((a \ 256) And &HFF&, (b \ 256) And &HFF&, c)
    r = (hi * 256) Or lo
    If r = 0 Then gZ80F = gZ80F Or 64 Else gZ80F = gZ80F And &HBF&
    gZ80WZ = (a + 1) And &HFFFF&
    Add16 = r
End Function

'================================================
' Sub16
'================================================
Private Function Sub16(ByVal a As Long, ByVal b As Long, ByVal cy As Long) As Long
    Dim lo As Long
    Dim hi As Long
    Dim c  As Long
    Dim r  As Long
    lo = Sub8(a And &HFF&, b And &HFF&, cy)
    c = gZ80F And 1
    hi = Sub8((a \ 256) And &HFF&, (b \ 256) And &HFF&, c)
    r = (hi * 256) Or lo
    If r = 0 Then gZ80F = gZ80F Or 64 Else gZ80F = gZ80F And &HBF&
    gZ80WZ = (a + 1) And &HFFFF&
    Sub16 = r
End Function

'================================================
' AddHL
'================================================
Private Sub AddHL(ByVal v As Long)
    Dim keep As Long
    Dim r    As Long
    keep = gZ80F And &HC4&
    r = Add16(GetHL(), v, 0)
    gZ80F = (gZ80F And &H39&) Or keep
    SetHL r
End Sub

'================================================
' AddIZ
'================================================
Private Sub AddIZ(ByRef iz As Long, ByVal v As Long)
    Dim keep As Long
    Dim r    As Long
    keep = gZ80F And &HC4&
    r = Add16(iz, v, 0)
    gZ80F = (gZ80F And &H39&) Or keep
    iz = r And &HFFFF&
End Sub

'================================================
' AdcHL
'================================================
Private Sub AdcHL(ByVal v As Long)
    Dim r As Long
    r = Add16(GetHL(), v, gZ80F And 1)
    If r = 0 Then gZ80F = gZ80F Or 64
    If r >= 32768 Then gZ80F = gZ80F Or 128
    SetHL r
End Sub

'================================================
' SbcHL
'================================================
Private Sub SbcHL(ByVal v As Long)
    Dim r As Long
    r = Sub16(GetHL(), v, gZ80F And 1)
    If r = 0 Then gZ80F = gZ80F Or 64
    If r >= 32768 Then gZ80F = gZ80F Or 128
    SetHL r
End Sub

'================================================
' Inc8
'================================================
Private Function Inc8(ByVal a As Long) As Long
    Dim c As Long
    c = gZ80F And 1
    Inc8 = Add8(a, 1, 0)
    gZ80F = (gZ80F And &HFE&) Or c
End Function

'================================================
' Dec8
'================================================
Private Function Dec8(ByVal a As Long) As Long
    Dim c As Long
    c = gZ80F And 1
    Dec8 = Sub8(a, 1, 0)
    gZ80F = (gZ80F And &HFE&) Or c
End Function

'================================================
' LogicAnd
'================================================
Private Sub LogicAnd(ByVal v As Long)
    Dim r As Long
    r = gZ80A And v
    gZ80F = (r And &HA8&) Or 16 Or gParity(r)
    If r = 0 Then gZ80F = gZ80F Or 64
    gZ80A = r
End Sub

'================================================
' LogicXor
'================================================
Private Sub LogicXor(ByVal v As Long)
    Dim r As Long
    r = gZ80A Xor v
    gZ80F = (r And &HA8&) Or gParity(r)
    If r = 0 Then gZ80F = gZ80F Or 64
    gZ80A = r
End Sub

'================================================
' LogicOr
'================================================
Private Sub LogicOr(ByVal v As Long)
    Dim r As Long
    r = gZ80A Or v
    gZ80F = (r And &HA8&) Or gParity(r)
    If r = 0 Then gZ80F = gZ80F Or 64
    gZ80A = r
End Sub

'================================================
' CpA
'================================================
Private Sub CpA(ByVal v As Long)
    Dim r As Long
    r = Sub8(gZ80A, v, 0)
    gZ80F = (gZ80F And &HD7&) Or (v And &H28&)
End Sub

'//////////////////////////////////////////////////////////////////////////////
' CB rotate / shift helpers
'//////////////////////////////////////////////////////////////////////////////

'================================================
' CbRlc
'================================================
Private Function CbRlc(ByVal v As Long) As Long
    Dim old As Long
    Dim r   As Long
    old = (v \ 128) And 1
    r = ((v * 2) Or old) And &HFF&
    gZ80F = (r And &HA8&) Or gParity(r) Or old
    If r = 0 Then gZ80F = gZ80F Or 64
    CbRlc = r
End Function

'================================================
' CbRrc
'================================================
Private Function CbRrc(ByVal v As Long) As Long
    Dim old As Long
    Dim r   As Long
    old = v And 1
    r = (v \ 2) Or (old * 128)
    gZ80F = (r And &HA8&) Or gParity(r) Or old
    If r = 0 Then gZ80F = gZ80F Or 64
    CbRrc = r
End Function

'================================================
' CbRl
'================================================
Private Function CbRl(ByVal v As Long) As Long
    Dim old As Long
    Dim r   As Long
    Dim c   As Long
    c = gZ80F And 1
    old = (v \ 128) And 1
    r = ((v * 2) Or c) And &HFF&
    gZ80F = (r And &HA8&) Or gParity(r) Or old
    If r = 0 Then gZ80F = gZ80F Or 64
    CbRl = r
End Function

'================================================
' CbRr
'================================================
Private Function CbRr(ByVal v As Long) As Long
    Dim old As Long
    Dim r   As Long
    Dim c   As Long
    c = gZ80F And 1
    old = v And 1
    r = (v \ 2) Or (c * 128)
    gZ80F = (r And &HA8&) Or gParity(r) Or old
    If r = 0 Then gZ80F = gZ80F Or 64
    CbRr = r
End Function

'================================================
' CbSla
'================================================
Private Function CbSla(ByVal v As Long) As Long
    Dim old As Long
    Dim r   As Long
    old = (v \ 128) And 1
    r = (v * 2) And &HFF&
    gZ80F = (r And &HA8&) Or gParity(r) Or old
    If r = 0 Then gZ80F = gZ80F Or 64
    CbSla = r
End Function

'================================================
' CbSll
'================================================
Private Function CbSll(ByVal v As Long) As Long
    Dim old As Long
    Dim r   As Long
    old = (v \ 128) And 1
    r = ((v * 2) Or 1) And &HFF&
    gZ80F = (r And &HA8&) Or gParity(r) Or old
    CbSll = r
End Function

'================================================
' CbSra
'================================================
Private Function CbSra(ByVal v As Long) As Long
    Dim old As Long
    Dim r   As Long
    old = v And 1
    r = (v \ 2) Or (v And &H80&)
    gZ80F = (r And &HA8&) Or gParity(r) Or old
    If r = 0 Then gZ80F = gZ80F Or 64
    CbSra = r
End Function

'================================================
' CbSrl
'================================================
Private Function CbSrl(ByVal v As Long) As Long
    Dim old As Long
    Dim r   As Long
    old = v And 1
    r = v \ 2
    gZ80F = (r And &HA8&) Or gParity(r) Or old
    If r = 0 Then gZ80F = gZ80F Or 64
    CbSrl = r
End Function

'================================================
' CbBit
'================================================
Private Function CbBit(ByVal v As Long, ByVal n As Long) As Long
    Dim r  As Long
    Dim cy As Long
    r = v And (2 ^ n)
    cy = gZ80F And 1
    gZ80F = (v And &H28&) Or 16 Or cy
    If r = 0 Then gZ80F = gZ80F Or 68
    If (n = 7) And ((v And &H80&) <> 0) Then gZ80F = gZ80F Or 128
    CbBit = r
End Function

'//////////////////////////////////////////////////////////////////////////////
' Block instructions
'//////////////////////////////////////////////////////////////////////////////

'================================================
' DoLdi
'================================================
Private Sub DoLdi()
    Dim de  As Long
    Dim hl  As Long
    Dim v   As Long
    Dim r   As Long
    Dim tmp As Long
    de = GetDE(): hl = GetHL()
    v = RB(hl)
    WB de, v
    SetHL (hl + 1) And &HFFFF&
    SetDE (de + 1) And &HFFFF&
    SetBC (GetBC() - 1) And &HFFFF&
    tmp = (v + gZ80A) And &HFF&
    gZ80F = (gZ80F And &HC1&) Or (tmp And 8) Or ((tmp And 2) * 16)
    If GetBC() <> 0 Then gZ80F = gZ80F Or 4
End Sub

'================================================
' DoLdd
'================================================
Private Sub DoLdd()
    DoLdi
    SetHL (GetHL() - 2) And &HFFFF&
    SetDE (GetDE() - 2) And &HFFFF&
End Sub

'================================================
' DoCpi
'================================================
Private Sub DoCpi()
    Dim cf  As Long
    Dim r   As Long
    Dim hl  As Long
    Dim tmp As Long
    cf = gZ80F And 1
    hl = GetHL()
    r = Sub8(gZ80A, RB(hl), 0)
    SetHL (hl + 1) And &HFFFF&
    SetBC (GetBC() - 1) And &HFFFF&
    tmp = (r - ((gZ80F \ 16) And 1)) And &HFF&
    gZ80F = (gZ80F And &HD3&) Or (tmp And 8) Or ((tmp And 2) * 16)
    If GetBC() <> 0 Then gZ80F = gZ80F Or 4
    gZ80F = (gZ80F And &HFE&) Or cf
    gZ80WZ = (gZ80WZ + 1) And &HFFFF&
End Sub

'================================================
' DoCpd
'================================================
Private Sub DoCpd()
    DoCpi
    SetHL (GetHL() - 2) And &HFFFF&
    gZ80WZ = (gZ80WZ - 2) And &HFFFF&
End Sub

'================================================
' InRC
'================================================
Private Sub InRC(ByRef reg As Long)
    Dim v As Long
    v = GX_IoRead8(GetBC())
    reg = v
    gZ80F = (gZ80F And &H29&) Or (v And &H80&) Or gParity(v)
    If v = 0 Then gZ80F = gZ80F Or 64
End Sub

'================================================
' DoBlockIn
'================================================
Private Sub DoBlockIn(ByVal direction As Long)
    Dim v      As Long
    Dim hl     As Long
    Dim portBc As Long
    portBc = GetBC()
    gZ80WZ = (portBc + direction) And &HFFFF&
    v = GX_IoRead8(portBc)
    hl = GetHL()
    WB hl, v
    SetHL (hl + direction) And &HFFFF&
    gZ80B = (gZ80B - 1) And &HFF&
    gZ80F = (gZ80F And &HFE&) Or 2
    If gZ80B = 0 Then gZ80F = gZ80F Or 64 Else gZ80F = gZ80F And &HBF&
End Sub

'================================================
' DoIni
'================================================
Private Sub DoIni()
    DoBlockIn 1
End Sub

'================================================
' DoInd
'================================================
Private Sub DoInd()
    DoBlockIn -1
End Sub

'================================================
' DoBlockOut
'================================================
Private Sub DoBlockOut(ByVal direction As Long)
    Dim hl As Long
    Dim v  As Long
    hl = GetHL()
    v = RB(hl)
    gZ80B = (gZ80B - 1) And &HFF&
    gZ80WZ = (GetBC() + direction) And &HFFFF&
    GX_IoWrite8 GetBC(), v
    SetHL (hl + direction) And &HFFFF&
    gZ80F = (gZ80F And &HFE&) Or 2
    If gZ80B = 0 Then gZ80F = gZ80F Or 64 Else gZ80F = gZ80F And &HBF&
End Sub

'================================================
' DoOuti
'================================================
Private Sub DoOuti()
    DoBlockOut 1
End Sub

'================================================
' DoOutd
'================================================
Private Sub DoOutd()
    DoBlockOut -1
End Sub

'================================================
' DoDaa
'================================================
Private Sub DoDaa()
    Dim corr As Long
    Dim a    As Long
    Dim f    As Long
    Dim nf   As Boolean
    Dim cf   As Boolean
    Dim hf   As Boolean
    Dim newH As Boolean
    a = gZ80A
    f = gZ80F
    corr = 0
    nf = (f And 2) <> 0
    cf = (f And 1) <> 0
    hf = (f And 16) <> 0
    If ((a And &HF&) > 9) Or hf Then corr = corr + 6
    If (a > &H99&) Or cf Then
        corr = corr + &H60&
        cf = True
    End If
    If nf Then
        newH = hf And ((a And &HF&) < 6)
        a = (a - corr) And &HFF&
    Else
        newH = ((a And &HF&) > 9)
        a = (a + corr) And &HFF&
    End If
    gZ80A = a
    f = (a And &HA8&) Or gParity(a)
    If newH Then f = f Or 16
    If cf Then f = f Or 1
    If nf Then f = f Or 2
    If a = 0 Then f = f Or 64
    gZ80F = f
End Sub

'================================================
' Displace
'================================================
Private Function Displace(ByVal baseAddr As Long, ByVal d As Long) As Long
    If d >= 128 Then d = d - 256
    Displace = (baseAddr + d) And &HFFFF&
    gZ80WZ = Displace
End Function

'//////////////////////////////////////////////////////////////////////////////
' Interrupt processing and step
'//////////////////////////////////////////////////////////////////////////////

'================================================
' ProcessInterrupts
'================================================
Private Sub ProcessInterrupts()
    Dim vec As Long
    If gZ80NmiPending Then
        gZ80NmiPending = False
        gZ80Halted = False
        gZ80Iff1 = False
        IncR
        gZ80Cyc = gZ80Cyc + 11
        CallTo &H66&
        Exit Sub
    End If
    If gZ80IntPending Then
        If gZ80Iff1 Then
            gZ80IntPending = False
            gZ80Halted = False
            gZ80Iff1 = False
            gZ80Iff2 = False
            IncR
            gZ80IntData = GX_IntAck(gZ80IM) And &HFF&
            Select Case gZ80IM
                Case 0
                    gZ80Cyc = gZ80Cyc + 11
                    ExecOpcode gZ80IntData
                Case 1
                    gZ80Cyc = gZ80Cyc + 13
                    CallTo &H38&
                Case 2
                    gZ80Cyc = gZ80Cyc + 19
                    vec = RW((gZ80I * 256) Or gZ80IntData)
                    CallTo vec
                Case Else
                    gZ80Cyc = gZ80Cyc + 13
                    CallTo &H38&
            End Select
        End If
    End If
End Sub

'================================================
' Z80_Step
'================================================
Public Sub Z80_Step()
    Dim op As Long
    If gZ80NmiPending Then
        ProcessInterrupts
        Exit Sub
    End If
    If gZ80IffDelay > 0 Then
        gZ80IffDelay = gZ80IffDelay - 1
    ElseIf gZ80IntPending And gZ80Iff1 Then
        ProcessInterrupts
        Exit Sub
    End If
    If gZ80Halted Then
        ExecOpcode 0
    Else
        op = NextB()
        ExecOpcode op
    End If
End Sub

'================================================
' Z80_Run
' Run until at least targetCyc total cycles have been consumed by the CPU.
'================================================
Public Sub Z80_Run(ByVal targetCyc As Long)
    Do While gZ80Cyc < targetCyc
        Z80_Step
    Loop
End Sub

'//////////////////////////////////////////////////////////////////////////////
' Main opcode dispatch
'//////////////////////////////////////////////////////////////////////////////

'================================================
' ExecOpcode
'================================================
Public Sub ExecOpcode(ByVal opcode As Long)
    Dim addr As Long
    Dim val  As Long
    Dim tmp  As Long
    Dim a    As Long
    Dim b    As Long
    Dim c    As Long
    Dim d    As Long
    Dim e    As Long
    Dim h    As Long
    Dim l    As Long
    Dim f    As Long
    Dim res  As Long
    Dim port As Long
    opcode = opcode And &HFF&
    gZ80Cyc = gZ80Cyc + gCyc00(opcode)
    IncR
    Select Case opcode
        Case &H7F&: gZ80A = gZ80A
        Case &H78&: gZ80A = gZ80B
        Case &H79&: gZ80A = gZ80C
        Case &H7A&: gZ80A = gZ80D
        Case &H7B&: gZ80A = gZ80E
        Case &H7C&: gZ80A = gZ80H
        Case &H7D&: gZ80A = gZ80L
        Case &H47&: gZ80B = gZ80A
        Case &H40&: gZ80B = gZ80B
        Case &H41&: gZ80B = gZ80C
        Case &H42&: gZ80B = gZ80D
        Case &H43&: gZ80B = gZ80E
        Case &H44&: gZ80B = gZ80H
        Case &H45&: gZ80B = gZ80L
        Case &H4F&: gZ80C = gZ80A
        Case &H48&: gZ80C = gZ80B
        Case &H49&: gZ80C = gZ80C
        Case &H4A&: gZ80C = gZ80D
        Case &H4B&: gZ80C = gZ80E
        Case &H4C&: gZ80C = gZ80H
        Case &H4D&: gZ80C = gZ80L
        Case &H57&: gZ80D = gZ80A
        Case &H50&: gZ80D = gZ80B
        Case &H51&: gZ80D = gZ80C
        Case &H52&: gZ80D = gZ80D
        Case &H53&: gZ80D = gZ80E
        Case &H54&: gZ80D = gZ80H
        Case &H55&: gZ80D = gZ80L
        Case &H5F&: gZ80E = gZ80A
        Case &H58&: gZ80E = gZ80B
        Case &H59&: gZ80E = gZ80C
        Case &H5A&: gZ80E = gZ80D
        Case &H5B&: gZ80E = gZ80E
        Case &H5C&: gZ80E = gZ80H
        Case &H5D&: gZ80E = gZ80L
        Case &H67&: gZ80H = gZ80A
        Case &H60&: gZ80H = gZ80B
        Case &H61&: gZ80H = gZ80C
        Case &H62&: gZ80H = gZ80D
        Case &H63&: gZ80H = gZ80E
        Case &H64&: gZ80H = gZ80H
        Case &H65&: gZ80H = gZ80L
        Case &H6F&: gZ80L = gZ80A
        Case &H68&: gZ80L = gZ80B
        Case &H69&: gZ80L = gZ80C
        Case &H6A&: gZ80L = gZ80D
        Case &H6B&: gZ80L = gZ80E
        Case &H6C&: gZ80L = gZ80H
        Case &H6D&: gZ80L = gZ80L
        Case &H7E&: gZ80A = RB(GetHL())
        Case &H46&: gZ80B = RB(GetHL())
        Case &H4E&: gZ80C = RB(GetHL())
        Case &H56&: gZ80D = RB(GetHL())
        Case &H5E&: gZ80E = RB(GetHL())
        Case &H66&: gZ80H = RB(GetHL())
        Case &H6E&: gZ80L = RB(GetHL())
        Case &H77&: WB GetHL(), gZ80A
        Case &H70&: WB GetHL(), gZ80B
        Case &H71&: WB GetHL(), gZ80C
        Case &H72&: WB GetHL(), gZ80D
        Case &H73&: WB GetHL(), gZ80E
        Case &H74&: WB GetHL(), gZ80H
        Case &H75&: WB GetHL(), gZ80L
        Case &H3E&: gZ80A = NextB()
        Case &H06&: gZ80B = NextB()
        Case &H0E&: gZ80C = NextB()
        Case &H16&: gZ80D = NextB()
        Case &H1E&: gZ80E = NextB()
        Case &H26&: gZ80H = NextB()
        Case &H2E&: gZ80L = NextB()
        Case &H36&: WB GetHL(), NextB()
        Case &H0A&
            addr = GetBC()
            gZ80A = RB(addr)
            gZ80WZ = (addr + 1) And &HFFFF&
        Case &H1A&
            addr = GetDE()
            gZ80A = RB(addr)
            gZ80WZ = (addr + 1) And &HFFFF&
        Case &H3A&
            addr = NextW()
            gZ80A = RB(addr)
            gZ80WZ = (addr + 1) And &HFFFF&
        Case &H02&
            addr = GetBC()
            WB addr, gZ80A
            gZ80WZ = (gZ80A * 256) Or ((addr + 1) And &HFF&)
        Case &H12&
            addr = GetDE()
            WB addr, gZ80A
            gZ80WZ = (gZ80A * 256) Or ((addr + 1) And &HFF&)
        Case &H32&
            addr = NextW()
            WB addr, gZ80A
            gZ80WZ = (gZ80A * 256) Or ((addr + 1) And &HFF&)
        Case &H01&: SetBC NextW()
        Case &H11&: SetDE NextW()
        Case &H21&: SetHL NextW()
        Case &H31&: gZ80SP = NextW()
        Case &H2A&
            addr = NextW()
            SetHL RW(addr)
            gZ80WZ = (addr + 1) And &HFFFF&
        Case &H22&
            addr = NextW()
            WW addr, GetHL()
            gZ80WZ = (addr + 1) And &HFFFF&
        Case &HF9&: gZ80SP = GetHL()
        Case &HEB&
            addr = GetDE()
            SetDE GetHL()
            SetHL addr
        Case &HE3&
            val = RW(gZ80SP)
            WW gZ80SP, GetHL()
            SetHL val
            gZ80WZ = val
        Case &H87&: gZ80A = Add8(gZ80A, gZ80A, 0)
        Case &H80&: gZ80A = Add8(gZ80A, gZ80B, 0)
        Case &H81&: gZ80A = Add8(gZ80A, gZ80C, 0)
        Case &H82&: gZ80A = Add8(gZ80A, gZ80D, 0)
        Case &H83&: gZ80A = Add8(gZ80A, gZ80E, 0)
        Case &H84&: gZ80A = Add8(gZ80A, gZ80H, 0)
        Case &H85&: gZ80A = Add8(gZ80A, gZ80L, 0)
        Case &H86&: gZ80A = Add8(gZ80A, RB(GetHL()), 0)
        Case &HC6&: gZ80A = Add8(gZ80A, NextB(), 0)
        Case &H8F&: gZ80A = Add8(gZ80A, gZ80A, gZ80F And 1)
        Case &H88&: gZ80A = Add8(gZ80A, gZ80B, gZ80F And 1)
        Case &H89&: gZ80A = Add8(gZ80A, gZ80C, gZ80F And 1)
        Case &H8A&: gZ80A = Add8(gZ80A, gZ80D, gZ80F And 1)
        Case &H8B&: gZ80A = Add8(gZ80A, gZ80E, gZ80F And 1)
        Case &H8C&: gZ80A = Add8(gZ80A, gZ80H, gZ80F And 1)
        Case &H8D&: gZ80A = Add8(gZ80A, gZ80L, gZ80F And 1)
        Case &H8E&: gZ80A = Add8(gZ80A, RB(GetHL()), gZ80F And 1)
        Case &HCE&: gZ80A = Add8(gZ80A, NextB(), gZ80F And 1)
        Case &H97&: gZ80A = Sub8(gZ80A, gZ80A, 0)
        Case &H90&: gZ80A = Sub8(gZ80A, gZ80B, 0)
        Case &H91&: gZ80A = Sub8(gZ80A, gZ80C, 0)
        Case &H92&: gZ80A = Sub8(gZ80A, gZ80D, 0)
        Case &H93&: gZ80A = Sub8(gZ80A, gZ80E, 0)
        Case &H94&: gZ80A = Sub8(gZ80A, gZ80H, 0)
        Case &H95&: gZ80A = Sub8(gZ80A, gZ80L, 0)
        Case &H96&: gZ80A = Sub8(gZ80A, RB(GetHL()), 0)
        Case &HD6&: gZ80A = Sub8(gZ80A, NextB(), 0)
        Case &H9F&: gZ80A = Sub8(gZ80A, gZ80A, gZ80F And 1)
        Case &H98&: gZ80A = Sub8(gZ80A, gZ80B, gZ80F And 1)
        Case &H99&: gZ80A = Sub8(gZ80A, gZ80C, gZ80F And 1)
        Case &H9A&: gZ80A = Sub8(gZ80A, gZ80D, gZ80F And 1)
        Case &H9B&: gZ80A = Sub8(gZ80A, gZ80E, gZ80F And 1)
        Case &H9C&: gZ80A = Sub8(gZ80A, gZ80H, gZ80F And 1)
        Case &H9D&: gZ80A = Sub8(gZ80A, gZ80L, gZ80F And 1)
        Case &H9E&: gZ80A = Sub8(gZ80A, RB(GetHL()), gZ80F And 1)
        Case &HDE&: gZ80A = Sub8(gZ80A, NextB(), gZ80F And 1)
        Case &H09&: AddHL GetBC()
        Case &H19&: AddHL GetDE()
        Case &H29&: AddHL GetHL()
        Case &H39&: AddHL gZ80SP
        Case &HF3&
            gZ80Iff1 = False
            gZ80Iff2 = False
        Case &HFB&
            gZ80Iff1 = True
            gZ80Iff2 = True
            gZ80IffDelay = 1
        Case &H00&:
        Case &H76&: gZ80Halted = True
        Case &H3C&: gZ80A = Inc8(gZ80A)
        Case &H04&: gZ80B = Inc8(gZ80B)
        Case &H0C&: gZ80C = Inc8(gZ80C)
        Case &H14&: gZ80D = Inc8(gZ80D)
        Case &H1C&: gZ80E = Inc8(gZ80E)
        Case &H24&: gZ80H = Inc8(gZ80H)
        Case &H2C&: gZ80L = Inc8(gZ80L)
        Case &H34&
            addr = GetHL()
            res = Inc8(RB(addr))
            WB addr, res
        Case &H3D&: gZ80A = Dec8(gZ80A)
        Case &H05&: gZ80B = Dec8(gZ80B)
        Case &H0D&: gZ80C = Dec8(gZ80C)
        Case &H15&: gZ80D = Dec8(gZ80D)
        Case &H1D&: gZ80E = Dec8(gZ80E)
        Case &H25&: gZ80H = Dec8(gZ80H)
        Case &H2D&: gZ80L = Dec8(gZ80L)
        Case &H35&
            addr = GetHL()
            res = Dec8(RB(addr))
            WB addr, res
        Case &H03&: SetBC (GetBC() + 1) And &HFFFF&
        Case &H13&: SetDE (GetDE() + 1) And &HFFFF&
        Case &H23&: SetHL (GetHL() + 1) And &HFFFF&
        Case &H33&: gZ80SP = (gZ80SP + 1) And &HFFFF&
        Case &H0B&: SetBC (GetBC() - 1) And &HFFFF&
        Case &H1B&: SetDE (GetDE() - 1) And &HFFFF&
        Case &H2B&: SetHL (GetHL() - 1) And &HFFFF&
        Case &H3B&: gZ80SP = (gZ80SP - 1) And &HFFFF&
        Case &H27&: DoDaa
        Case &H2F&
            gZ80A = gZ80A Xor &HFF&
            gZ80F = (gZ80F And &HC5&) Or (gZ80A And &H28&) Or 18
        Case &H37&
            gZ80F = (gZ80F And &HC4&) Or (gZ80A And &H28&) Or 1
        Case &H3F&
            tmp = gZ80F And 1
            gZ80F = (gZ80F And &HC4&) Or (gZ80A And &H28&) Or (tmp * 16) Or (1 - tmp)
        Case &H07&
            tmp = (gZ80A \ 128) And 1
            gZ80A = ((gZ80A * 2) Or tmp) And &HFF&
            gZ80F = (gZ80F And &HC4&) Or (gZ80A And &H28&) Or tmp
        Case &H0F&
            tmp = gZ80A And 1
            gZ80A = (gZ80A \ 2) Or (tmp * 128)
            gZ80F = (gZ80F And &HC4&) Or (gZ80A And &H28&) Or tmp
        Case &H17&
            tmp = (gZ80A \ 128) And 1
            gZ80A = ((gZ80A * 2) Or (gZ80F And 1)) And &HFF&
            gZ80F = (gZ80F And &HC4&) Or (gZ80A And &H28&) Or tmp
        Case &H1F&
            tmp = gZ80A And 1
            gZ80A = (gZ80A \ 2) Or ((gZ80F And 1) * 128)
            gZ80F = (gZ80F And &HC4&) Or (gZ80A And &H28&) Or tmp
        Case &HA7&: LogicAnd gZ80A
        Case &HA0&: LogicAnd gZ80B
        Case &HA1&: LogicAnd gZ80C
        Case &HA2&: LogicAnd gZ80D
        Case &HA3&: LogicAnd gZ80E
        Case &HA4&: LogicAnd gZ80H
        Case &HA5&: LogicAnd gZ80L
        Case &HA6&: LogicAnd RB(GetHL())
        Case &HE6&: LogicAnd NextB()
        Case &HAF&: LogicXor gZ80A
        Case &HA8&: LogicXor gZ80B
        Case &HA9&: LogicXor gZ80C
        Case &HAA&: LogicXor gZ80D
        Case &HAB&: LogicXor gZ80E
        Case &HAC&: LogicXor gZ80H
        Case &HAD&: LogicXor gZ80L
        Case &HAE&: LogicXor RB(GetHL())
        Case &HEE&: LogicXor NextB()
        Case &HB7&: LogicOr gZ80A
        Case &HB0&: LogicOr gZ80B
        Case &HB1&: LogicOr gZ80C
        Case &HB2&: LogicOr gZ80D
        Case &HB3&: LogicOr gZ80E
        Case &HB4&: LogicOr gZ80H
        Case &HB5&: LogicOr gZ80L
        Case &HB6&: LogicOr RB(GetHL())
        Case &HF6&: LogicOr NextB()
        Case &HBF&: CpA gZ80A
        Case &HB8&: CpA gZ80B
        Case &HB9&: CpA gZ80C
        Case &HBA&: CpA gZ80D
        Case &HBB&: CpA gZ80E
        Case &HBC&: CpA gZ80H
        Case &HBD&: CpA gZ80L
        Case &HBE&: CpA RB(GetHL())
        Case &HFE&: CpA NextB()
        Case &HC3&: JumpTo NextW()
        Case &HC2&: CondJump ((gZ80F And 64) = 0)
        Case &HCA&: CondJump ((gZ80F And 64) <> 0)
        Case &HD2&: CondJump ((gZ80F And 1) = 0)
        Case &HDA&: CondJump ((gZ80F And 1) <> 0)
        Case &HE2&: CondJump ((gZ80F And 4) = 0)
        Case &HEA&: CondJump ((gZ80F And 4) <> 0)
        Case &HF2&: CondJump ((gZ80F And 128) = 0)
        Case &HFA&: CondJump ((gZ80F And 128) <> 0)
        Case &H10&
            gZ80B = (gZ80B - 1) And &HFF&
            CondJr (gZ80B <> 0)
        Case &H18&
            tmp = NextB()
            JrTo tmp
        Case &H20&: CondJr ((gZ80F And 64) = 0)
        Case &H28&: CondJr ((gZ80F And 64) <> 0)
        Case &H30&: CondJr ((gZ80F And 1) = 0)
        Case &H38&: CondJr ((gZ80F And 1) <> 0)
        Case &HE9&: gZ80PC = GetHL()
        Case &HCD&: CallTo NextW()
        Case &HC4&: CondCall ((gZ80F And 64) = 0)
        Case &HCC&: CondCall ((gZ80F And 64) <> 0)
        Case &HD4&: CondCall ((gZ80F And 1) = 0)
        Case &HDC&: CondCall ((gZ80F And 1) <> 0)
        Case &HE4&: CondCall ((gZ80F And 4) = 0)
        Case &HEC&: CondCall ((gZ80F And 4) <> 0)
        Case &HF4&: CondCall ((gZ80F And 128) = 0)
        Case &HFC&: CondCall ((gZ80F And 128) <> 0)
        Case &HC9&: RetFrom
        Case &HC0&: CondRet ((gZ80F And 64) = 0)
        Case &HC8&: CondRet ((gZ80F And 64) <> 0)
        Case &HD0&: CondRet ((gZ80F And 1) = 0)
        Case &HD8&: CondRet ((gZ80F And 1) <> 0)
        Case &HE0&: CondRet ((gZ80F And 4) = 0)
        Case &HE8&: CondRet ((gZ80F And 4) <> 0)
        Case &HF0&: CondRet ((gZ80F And 128) = 0)
        Case &HF8&: CondRet ((gZ80F And 128) <> 0)
        Case &HC7&: CallTo &H00&
        Case &HCF&: CallTo &H08&
        Case &HD7&: CallTo &H10&
        Case &HDF&: CallTo &H18&
        Case &HE7&: CallTo &H20&
        Case &HEF&: CallTo &H28&
        Case &HF7&: CallTo &H30&
        Case &HFF&: CallTo &H38&
        Case &HC5&: PushW GetBC()
        Case &HD5&: PushW GetDE()
        Case &HE5&: PushW GetHL()
        Case &HF5&: PushW (gZ80A * 256) Or gZ80F
        Case &HC1&: SetBC PopW()
        Case &HD1&: SetDE PopW()
        Case &HE1&: SetHL PopW()
        Case &HF1&
            val = PopW()
            gZ80A = (val \ 256) And &HFF&
            gZ80F = val And &HFF&
        Case &HDB&
            port = (gZ80A * 256) Or NextB()
            a = gZ80A
            gZ80A = GX_IoRead8(port)
            gZ80WZ = (a * 256) Or ((gZ80A + 1) And &HFF&)
        Case &HD3&
            port = (gZ80A * 256) Or NextB()
            GX_IoWrite8 port, gZ80A
            gZ80WZ = (((port And &HFF&) + 1) And &HFF&) Or (gZ80A * 256)
        Case &H08&
            a = gZ80A: f = gZ80F
            gZ80A = gZ80A2: gZ80F = gZ80F2
            gZ80A2 = a: gZ80F2 = f
        Case &HD9&
            b = gZ80B: c = gZ80C: d = gZ80D: e = gZ80E: h = gZ80H: l = gZ80L
            gZ80B = gZ80B2: gZ80C = gZ80C2: gZ80D = gZ80D2: gZ80E = gZ80E2: gZ80H = gZ80H2: gZ80L = gZ80L2
            gZ80B2 = b: gZ80C2 = c: gZ80D2 = d: gZ80E2 = e: gZ80H2 = h: gZ80L2 = l
        Case &HCB&: ExecCB NextB()
        Case &HED&: ExecED NextB()
        Case &HDD&: ExecDDFD NextB(), True
        Case &HFD&: ExecDDFD NextB(), False
        Case Else
    End Select
End Sub

'//////////////////////////////////////////////////////////////////////////////
' DD / FD indexed opcodes
'//////////////////////////////////////////////////////////////////////////////

'================================================
' ExecDDFD
'================================================
Public Sub ExecDDFD(ByVal opcode As Long, ByVal isIX As Boolean)
    Dim iz   As Long
    Dim hz   As Long
    Dim lz   As Long
    Dim addr As Long
    Dim val  As Long
    Dim tmp  As Long
    Dim op   As Long
    opcode = opcode And &HFF&
    gZ80Cyc = gZ80Cyc + gCycDDFD(opcode)
    IncR
    If isIX Then iz = gZ80IX Else iz = gZ80IY
    hz = (iz \ 256) And &HFF&
    lz = iz And &HFF&
    Select Case opcode
        Case &HE1&: iz = PopW()
        Case &HE5&: PushW iz
        Case &HE9&: JumpTo iz
        Case &H09&: AddIZ iz, GetBC()
        Case &H19&: AddIZ iz, GetDE()
        Case &H29&: AddIZ iz, iz
        Case &H39&: AddIZ iz, gZ80SP
        Case &H84&: gZ80A = Add8(gZ80A, hz, 0)
        Case &H85&: gZ80A = Add8(gZ80A, iz And &HFF&, 0)
        Case &H8C&: gZ80A = Add8(gZ80A, hz, gZ80F And 1)
        Case &H8D&: gZ80A = Add8(gZ80A, iz And &HFF&, gZ80F And 1)
        Case &H86&
            addr = Displace(iz, NextB())
            gZ80A = Add8(gZ80A, RB(addr), 0)
        Case &H8E&
            addr = Displace(iz, NextB())
            gZ80A = Add8(gZ80A, RB(addr), gZ80F And 1)
        Case &H96&
            addr = Displace(iz, NextB())
            gZ80A = Sub8(gZ80A, RB(addr), 0)
        Case &H9E&
            addr = Displace(iz, NextB())
            gZ80A = Sub8(gZ80A, RB(addr), gZ80F And 1)
        Case &H94&: gZ80A = Sub8(gZ80A, hz, 0)
        Case &H95&: gZ80A = Sub8(gZ80A, iz And &HFF&, 0)
        Case &H9C&: gZ80A = Sub8(gZ80A, hz, gZ80F And 1)
        Case &H9D&: gZ80A = Sub8(gZ80A, iz And &HFF&, gZ80F And 1)
        Case &HA6&
            addr = Displace(iz, NextB())
            LogicAnd RB(addr)
        Case &HA4&: LogicAnd hz
        Case &HA5&: LogicAnd (iz And &HFF&)
        Case &HAE&
            addr = Displace(iz, NextB())
            LogicXor RB(addr)
        Case &HAC&: LogicXor hz
        Case &HAD&: LogicXor (iz And &HFF&)
        Case &HB6&
            addr = Displace(iz, NextB())
            LogicOr RB(addr)
        Case &HB4&: LogicOr hz
        Case &HB5&: LogicOr (iz And &HFF&)
        Case &HBE&
            addr = Displace(iz, NextB())
            CpA RB(addr)
        Case &HBC&: CpA hz
        Case &HBD&: CpA (iz And &HFF&)
        Case &H23&: iz = (iz + 1) And &HFFFF&
        Case &H2B&: iz = (iz - 1) And &HFFFF&
        Case &H34&
            addr = Displace(iz, NextB())
            tmp = Inc8(RB(addr))
            WB addr, tmp
        Case &H35&
            addr = Displace(iz, NextB())
            tmp = Dec8(RB(addr))
            WB addr, tmp
        Case &H24&: iz = lz Or (Inc8(hz) * 256)
        Case &H25&: iz = lz Or (Dec8(hz) * 256)
        Case &H2C&: iz = (hz * 256) Or Inc8(lz)
        Case &H2D&: iz = (hz * 256) Or Dec8(lz)
        Case &H2A&: iz = RW(NextW())
        Case &H22&: WW NextW(), iz
        Case &H21&: iz = NextW()
        Case &H36&
            addr = Displace(iz, NextB())
            WB addr, NextB()
        Case &H70&
            addr = Displace(iz, NextB())
            WB addr, gZ80B
        Case &H71&
            addr = Displace(iz, NextB())
            WB addr, gZ80C
        Case &H72&
            addr = Displace(iz, NextB())
            WB addr, gZ80D
        Case &H73&
            addr = Displace(iz, NextB())
            WB addr, gZ80E
        Case &H74&
            addr = Displace(iz, NextB())
            WB addr, gZ80H
        Case &H75&
            addr = Displace(iz, NextB())
            WB addr, gZ80L
        Case &H77&
            addr = Displace(iz, NextB())
            WB addr, gZ80A
        Case &H46&
            addr = Displace(iz, NextB())
            gZ80B = RB(addr)
        Case &H4E&
            addr = Displace(iz, NextB())
            gZ80C = RB(addr)
        Case &H56&
            addr = Displace(iz, NextB())
            gZ80D = RB(addr)
        Case &H5E&
            addr = Displace(iz, NextB())
            gZ80E = RB(addr)
        Case &H66&
            addr = Displace(iz, NextB())
            gZ80H = RB(addr)
        Case &H6E&
            addr = Displace(iz, NextB())
            gZ80L = RB(addr)
        Case &H7E&
            addr = Displace(iz, NextB())
            gZ80A = RB(addr)
        Case &H44&: gZ80B = hz
        Case &H4C&: gZ80C = hz
        Case &H54&: gZ80D = hz
        Case &H5C&: gZ80E = hz
        Case &H7C&: gZ80A = hz
        Case &H45&: gZ80B = lz
        Case &H4D&: gZ80C = lz
        Case &H55&: gZ80D = lz
        Case &H5D&: gZ80E = lz
        Case &H7D&: gZ80A = lz
        Case &H60&: iz = lz Or (gZ80B * 256)
        Case &H61&: iz = lz Or (gZ80C * 256)
        Case &H62&: iz = lz Or (gZ80D * 256)
        Case &H63&: iz = lz Or (gZ80E * 256)
        Case &H64&:
        Case &H65&: iz = lz Or (lz * 256)
        Case &H67&: iz = lz Or (gZ80A * 256)
        Case &H26&: iz = lz Or (NextB() * 256)
        Case &H68&: iz = (hz * 256) Or gZ80B
        Case &H69&: iz = (hz * 256) Or gZ80C
        Case &H6A&: iz = (hz * 256) Or gZ80D
        Case &H6B&: iz = (hz * 256) Or gZ80E
        Case &H6C&: iz = (hz * 256) Or hz
        Case &H6D&:
        Case &H6F&: iz = (hz * 256) Or gZ80A
        Case &H2E&: iz = (hz * 256) Or NextB()
        Case &HF9&: gZ80SP = iz
        Case &HE3&
            val = RW(gZ80SP)
            WW gZ80SP, iz
            iz = val
            gZ80WZ = val
        Case &HCB&
            addr = Displace(iz, NextB())
            op = NextB()
            ExecDCB op, addr
        Case Else
            ExecOpcode opcode
            gZ80R = (gZ80R And &H80&) Or ((gZ80R - 1) And &H7F&)
    End Select
    iz = iz And &HFFFF&
    If isIX Then gZ80IX = iz Else gZ80IY = iz
End Sub

'//////////////////////////////////////////////////////////////////////////////
' CB prefix
'//////////////////////////////////////////////////////////////////////////////

'================================================
' CbReadReg
'================================================
Private Function CbReadReg(ByVal z As Long, ByRef isMem As Boolean) As Long
    isMem = False
    Select Case z
        Case 0: CbReadReg = gZ80B
        Case 1: CbReadReg = gZ80C
        Case 2: CbReadReg = gZ80D
        Case 3: CbReadReg = gZ80E
        Case 4: CbReadReg = gZ80H
        Case 5: CbReadReg = gZ80L
        Case 6
            isMem = True
            CbReadReg = RB(GetHL())
        Case Else: CbReadReg = gZ80A
    End Select
End Function

'================================================
' CbWriteReg
'================================================
Private Sub CbWriteReg(ByVal z As Long, ByVal v As Long, ByVal isMem As Boolean)
    Select Case z
        Case 0: gZ80B = v
        Case 1: gZ80C = v
        Case 2: gZ80D = v
        Case 3: gZ80E = v
        Case 4: gZ80H = v
        Case 5: gZ80L = v
        Case 6: WB GetHL(), v
        Case Else: gZ80A = v
    End Select
End Sub

'================================================
' ExecCB
'================================================
Public Sub ExecCB(ByVal opcode As Long)
    Dim x     As Long
    Dim y     As Long
    Dim z     As Long
    Dim v     As Long
    Dim r     As Long
    Dim isMem As Boolean
    opcode = opcode And &HFF&
    gZ80Cyc = gZ80Cyc + 8
    IncR
    x = (opcode \ 64) And 3
    y = (opcode \ 8) And 7
    z = opcode And 7
    v = CbReadReg(z, isMem)
    If x = 0 Then
        Select Case y
            Case 0: r = CbRlc(v)
            Case 1: r = CbRrc(v)
            Case 2: r = CbRl(v)
            Case 3: r = CbRr(v)
            Case 4: r = CbSla(v)
            Case 5: r = CbSra(v)
            Case 6: r = CbSll(v)
            Case 7: r = CbSrl(v)
        End Select
        gZ80F = gZ80F Or 0
    ElseIf x = 1 Then
        r = CbBit(v, y)
        If z = 6 Then
            gZ80F = (gZ80F And &HD7&) Or (((gZ80WZ \ 256) And &H28&))
            gZ80Cyc = gZ80Cyc + 4
        End If
    ElseIf x = 2 Then
        r = v And (255 Xor (2 ^ y))
    Else
        r = v Or (2 ^ y)
    End If
    If x <> 1 Then
        If isMem Then
            WB GetHL(), r
            gZ80Cyc = gZ80Cyc + 7
        Else
            CbWriteReg z, r, False
        End If
    End If
End Sub

'//////////////////////////////////////////////////////////////////////////////
' DDCB / FDCB displaced CB opcodes
'//////////////////////////////////////////////////////////////////////////////

'================================================
' ExecDCB
'================================================
Public Sub ExecDCB(ByVal opcode As Long, ByVal addr As Long)
    Dim x As Long
    Dim y As Long
    Dim z As Long
    Dim v As Long
    Dim r As Long
    v = RB(addr)
    x = (opcode \ 64) And 3
    y = (opcode \ 8) And 7
    z = opcode And 7
    If x = 0 Then
        Select Case y
            Case 0: r = CbRlc(v)
            Case 1: r = CbRrc(v)
            Case 2: r = CbRl(v)
            Case 3: r = CbRr(v)
            Case 4: r = CbSla(v)
            Case 5: r = CbSra(v)
            Case 6: r = CbSll(v)
            Case 7: r = CbSrl(v)
        End Select
    ElseIf x = 1 Then
        r = CbBit(v, y)
        gZ80F = (gZ80F And &HD7&) Or (((addr \ 256) And &H28&))
    ElseIf x = 2 Then
        r = v And (255 Xor (2 ^ y))
    Else
        r = v Or (2 ^ y)
    End If
    If x <> 1 And z <> 6 Then
        Select Case z
            Case 0: gZ80B = r
            Case 1: gZ80C = r
            Case 2: gZ80D = r
            Case 3: gZ80E = r
            Case 4: gZ80H = r
            Case 5: gZ80L = r
            Case 7: gZ80A = r
        End Select
    End If
    If x = 1 Then
        gZ80Cyc = gZ80Cyc + 20
    Else
        WB addr, r
        gZ80Cyc = gZ80Cyc + 23
    End If
End Sub

'//////////////////////////////////////////////////////////////////////////////
' ED prefix
'//////////////////////////////////////////////////////////////////////////////

'================================================
' ExecED
'================================================
Public Sub ExecED(ByVal opcode As Long)
    Dim addr As Long
    Dim val  As Long
    Dim a    As Long
    Dim hl   As Long
    Dim tmp  As Long
    opcode = opcode And &HFF&
    gZ80Cyc = gZ80Cyc + gCycED(opcode)
    IncR
    Select Case opcode
        Case &H47&: gZ80I = gZ80A
        Case &H4F&: gZ80R = gZ80A
        Case &H57&
            gZ80A = gZ80I
            gZ80F = (gZ80F And &H29&) Or (gZ80A And &H80&)
            If gZ80A = 0 Then gZ80F = gZ80F Or 64
            If gZ80Iff2 Then gZ80F = gZ80F Or 4
        Case &H5F&
            gZ80A = gZ80R
            gZ80F = (gZ80F And &H29&) Or (gZ80A And &H80&)
            If gZ80A = 0 Then gZ80F = gZ80F Or 64
            If gZ80Iff2 Then gZ80F = gZ80F Or 4
        Case &H45&, &H55&, &H5D&, &H65&, &H6D&, &H75&, &H7D&
            gZ80Iff1 = gZ80Iff2
            RetFrom
        Case &H4D&: RetFrom
        Case &HA0&: DoLdi
        Case &HB0&
            DoLdi
            If GetBC() <> 0 Then
                gZ80PC = (gZ80PC - 2) And &HFFFF&
                gZ80Cyc = gZ80Cyc + 5
                gZ80WZ = (gZ80PC + 1) And &HFFFF&
            End If
        Case &HA8&: DoLdd
        Case &HB8&
            DoLdd
            If GetBC() <> 0 Then
                gZ80PC = (gZ80PC - 2) And &HFFFF&
                gZ80Cyc = gZ80Cyc + 5
                gZ80WZ = (gZ80PC + 1) And &HFFFF&
            End If
        Case &HA1&: DoCpi
        Case &HA9&: DoCpd
        Case &HB1&
            DoCpi
            If GetBC() <> 0 And ((gZ80F And 64) = 0) Then
                gZ80PC = (gZ80PC - 2) And &HFFFF&
                gZ80Cyc = gZ80Cyc + 5
                gZ80WZ = (gZ80PC + 1) And &HFFFF&
            Else
                gZ80WZ = (gZ80WZ + 1) And &HFFFF&
            End If
        Case &HB9&
            DoCpd
            If GetBC() <> 0 And ((gZ80F And 64) = 0) Then
                gZ80PC = (gZ80PC - 2) And &HFFFF&
                gZ80Cyc = gZ80Cyc + 5
            Else
                gZ80WZ = (gZ80WZ + 1) And &HFFFF&
            End If
        Case &H40&: InRC gZ80B
        Case &H48&: InRC gZ80C
        Case &H50&: InRC gZ80D
        Case &H58&: InRC gZ80E
        Case &H60&: InRC gZ80H
        Case &H68&: InRC gZ80L
        Case &H70&: InRC tmp
        Case &H78&
            InRC gZ80A
            gZ80WZ = (GetBC() + 1) And &HFFFF&
        Case &HA2&: DoIni
        Case &HB2&
            DoIni
            If gZ80B > 0 Then
                gZ80PC = (gZ80PC - 2) And &HFFFF&
                gZ80Cyc = gZ80Cyc + 5
            End If
        Case &HAA&: DoInd
        Case &HBA&
            DoInd
            If gZ80B > 0 Then
                gZ80PC = (gZ80PC - 2) And &HFFFF&
                gZ80Cyc = gZ80Cyc + 5
            End If
        Case &H41&: GX_IoWrite8 GetBC(), gZ80B
        Case &H49&: GX_IoWrite8 GetBC(), gZ80C
        Case &H51&: GX_IoWrite8 GetBC(), gZ80D
        Case &H59&: GX_IoWrite8 GetBC(), gZ80E
        Case &H61&: GX_IoWrite8 GetBC(), gZ80H
        Case &H69&: GX_IoWrite8 GetBC(), gZ80L
        Case &H71&: GX_IoWrite8 GetBC(), 0
        Case &H79&
            GX_IoWrite8 GetBC(), gZ80A
            gZ80WZ = (GetBC() + 1) And &HFFFF&
        Case &HA3&: DoOuti
        Case &HB3&
            DoOuti
            If gZ80B > 0 Then
                gZ80PC = (gZ80PC - 2) And &HFFFF&
                gZ80Cyc = gZ80Cyc + 5
            End If
        Case &HAB&: DoOutd
        Case &HBB&
            DoOutd
            If gZ80B > 0 Then
                gZ80PC = (gZ80PC - 2) And &HFFFF&
                gZ80Cyc = gZ80Cyc + 5
            End If
        Case &H42&: SbcHL GetBC()
        Case &H52&: SbcHL GetDE()
        Case &H62&: SbcHL GetHL()
        Case &H72&: SbcHL gZ80SP
        Case &H4A&: AdcHL GetBC()
        Case &H5A&: AdcHL GetDE()
        Case &H6A&: AdcHL GetHL()
        Case &H7A&: AdcHL gZ80SP
        Case &H43&
            addr = NextW(): WW addr, GetBC(): gZ80WZ = (addr + 1) And &HFFFF&
        Case &H53&
            addr = NextW(): WW addr, GetDE(): gZ80WZ = (addr + 1) And &HFFFF&
        Case &H63&
            addr = NextW(): WW addr, GetHL(): gZ80WZ = (addr + 1) And &HFFFF&
        Case &H73&
            addr = NextW(): WW addr, gZ80SP: gZ80WZ = (addr + 1) And &HFFFF&
        Case &H4B&
            addr = NextW(): SetBC RW(addr): gZ80WZ = (addr + 1) And &HFFFF&
        Case &H5B&
            addr = NextW(): SetDE RW(addr): gZ80WZ = (addr + 1) And &HFFFF&
        Case &H6B&
            addr = NextW(): SetHL RW(addr): gZ80WZ = (addr + 1) And &HFFFF&
        Case &H7B&
            addr = NextW(): gZ80SP = RW(addr): gZ80WZ = (addr + 1) And &HFFFF&
        Case &H44&, &H54&, &H64&, &H74&, &H4C&, &H5C&, &H6C&, &H7C&
            gZ80A = Sub8(0, gZ80A, 0)
        Case &H46&, &H66&: gZ80IM = 0
        Case &H56&, &H76&: gZ80IM = 1
        Case &H5E&, &H7E&: gZ80IM = 2
        Case &H67&
            a = gZ80A
            hl = GetHL()
            val = RB(hl)
            gZ80A = (a And &HF0&) Or (val And &HF&)
            WB hl, ((val \ 16) And &HF&) Or ((a And &HF&) * 16)
            gZ80F = (gZ80A And &HA8&) Or gParity(gZ80A)
            If gZ80A = 0 Then gZ80F = gZ80F Or 64
            gZ80WZ = (hl + 1) And &HFFFF&
        Case &H6F&
            a = gZ80A
            hl = GetHL()
            val = RB(hl)
            gZ80A = (a And &HF0&) Or ((val \ 16) And &HF&)
            WB hl, ((val And &HF&) * 16) Or (a And &HF&)
            gZ80F = (gZ80A And &HA8&) Or gParity(gZ80A)
            If gZ80A = 0 Then gZ80F = gZ80F Or 64
            gZ80WZ = (hl + 1) And &HFFFF&
        Case Else
    End Select
End Sub
