Attribute VB_Name = "LCR_API_Sha256"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: LCR_API_Sha256
'-------------------------------------------------------------------------------
' PURPOSE
'   Computes the SHA-256 digest of a byte array, as FIPS 180-4 defines it, in
'   plain VBA
'
' WHY THIS EXISTS
'   The input contract records the SHA-256 of every file as read and a run
'   fingerprint built from such digests. I decided on 2026-12-29 that the
'   API hashes in plain VBA, with no COM object and no Declare, so that the
'   workbook needs no exception in tools/vba-exceptions.json
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - LCR_API_Sha256_HashBytes: the digest of a byte array as 64
'       lower-case hexadecimal characters, the form of Python's hexdigest
'   Holds every 32-bit word of the algorithm as two Long halves of 16 bits,
'   each from 0 to 65535, so that no operation meets the sign bit of a
'   Long: additions carry from the low half to the high half, and each
'   rotation and shift is written out with its own powers of two
'
' ERROR POLICY
'   Raises nothing of its own. An array of more than 2^31 - 1 bytes cannot
'   exist in VBA, so every input has a defined digest
'
' DEPENDENCIES
'   VBA library only: no reference, no Excel object, no file, no clock
'
' NOTES
'   Checked against the FIPS 180-4 example vectors (the empty message,
'   "abc", the 448-bit two-block message and one million "a") by
'   tests/unit/TEST_LCR_API_Sha256.bas. The compression is written without
'   procedure calls in its loops, because a call per bit operation made a
'   file at the contract's limit of 64 MiB take far too long; the time is
'   measured and recorded by #259
'   Reference: FIPS 180-4, Secure Hash Standard, sections 4.1.2, 4.2.2,
'   5.1.1, 5.3.3 and 6.2
'
' UPDATED
'   2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const BLOCK_BYTES           As Long = 64            'Bytes in one message block
    Private Const LENGTH_BYTES          As Long = 8             'Bytes of the message length field
    Private Const HALF_MASK             As Long = 65535         'The 16 bits of a half word
    Private Const HALF_BASE             As Long = 65536         '2^16, the carry of a half word

    'The initial hash value of section 5.3.3, as FIPS 180-4 prints it
    Private Const INITIAL_HASH          As String = _
        "6a09e667 bb67ae85 3c6ef372 a54ff53a 510e527f 9b05688c 1f83d9ab 5be0cd19 "

    'The 64 round constants K of section 4.2.2, as FIPS 180-4 prints them
    Private Const ROUND_CONSTANTS       As String = _
        "428a2f98 71374491 b5c0fbcf e9b5dba5 3956c25b 59f111f1 923f82a4 ab1c5ed5 " & _
        "d807aa98 12835b01 243185be 550c7dc3 72be5d74 80deb1fe 9bdc06a7 c19bf174 " & _
        "e49b69c1 efbe4786 0fc19dc6 240ca1cc 2de92c6f 4a7484aa 5cb0a9dc 76f988da " & _
        "983e5152 a831c66d b00327c8 bf597fc7 c6e00bf3 d5a79147 06ca6351 14292967 " & _
        "27b70a85 2e1b2138 4d2c6dfc 53380d13 650a7354 766a0abb 81c2c92e 92722c85 " & _
        "a2bfe8a1 a81a664b c24b8b70 c76c51a3 d192e819 d6990624 f40e3585 106aa070 " & _
        "19a4c116 1e376c08 2748774c 34b0bcb5 391c0cb3 4ed8aa4a 5b9cca4f 682e6ff3 " & _
        "748f82ee 78a5636f 84c87814 8cc70208 90befffa a4506ceb bef9a3f7 c67178f2 "


'
'-------------------------------------------------------------------------------
'
'                                   DIGEST
'
'-------------------------------------------------------------------------------
'

Public Function LCR_API_Sha256_HashBytes( _
    ByRef Data() As Byte) As String
'
'-------------------------------------------------------------------------------
'                               HASH A BYTE ARRAY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the SHA-256 digest of every byte of Data
'
' WHY THIS EXISTS
'   The file digests and the run fingerprint of the input contract need one
'   hash function that runs inside the workbook without a COM object
'
' INPUTS
'   Data
'     The bytes to hash, from LBound to UBound in that order. Any lower
'     bound is accepted; an empty array (UBound below LBound) and an array
'     that was never dimensioned are both the empty message. Read only: the
'     array is ByRef because VBA passes arrays only by reference
'
' RETURNS
'   The digest as 64 lower-case hexadecimal characters, for example
'   e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855 for
'   the empty message
'
' BEHAVIOR
'   Hashes every complete 64-byte block of Data in place, then pads the
'   remaining bytes with the 0x80 byte, zero bytes and the message length
'   in bits as a 64-bit big-endian number, into one or two last blocks
'
' ERROR POLICY
'   None: every byte array has a digest
'
' DEPENDENCIES
'   LCR_API_Sha256_CountBytes, LCR_API_Sha256_LoadWords,
'   LCR_API_Sha256_CompressBlock
'
' NOTES
'   Typical call, with the bytes of a file already read by the host:
'
'       FileDigest = LCR_API_Sha256_HashBytes(FileBytes)
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME                 As String = "LCR_API_Sha256.LCR_API_Sha256_HashBytes"

    Dim StateHigh(0 To 7)           As Long         'High halves of the hash value H
    Dim StateLow(0 To 7)            As Long         'Low halves of the hash value H
    Dim RoundHigh(0 To 63)          As Long         'High halves of the constants K
    Dim RoundLow(0 To 63)           As Long         'Low halves of the constants K
    Dim ScheduleHigh(0 To 63)       As Long         'High halves of the schedule W, reused
    Dim ScheduleLow(0 To 63)        As Long         'Low halves of the schedule W, reused
    Dim Tail(0 To 127)              As Byte         'The last one or two blocks, padded
    Dim ByteCount                   As Long         'Bytes in Data
    Dim FirstIndex                  As Long         'Index of the first byte of Data
    Dim FullBlocks                  As Long         'Complete blocks taken from Data in place
    Dim TailLength                  As Long         'Bytes of Data after the complete blocks
    Dim TailBytes                   As Long         'Padded length of Tail: 64 or 128
    Dim BitCount                    As Double       'Message length in bits, not yet written
    Dim BlockIndex                  As Long         'Block being compressed
    Dim ByteIndex                   As Long         'Byte being copied or written
    Dim Digest                      As String       'Hexadecimal digest being built

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Load the initial hash value and the round constants
        LCR_API_Sha256_LoadWords INITIAL_HASH, StateHigh, StateLow
        LCR_API_Sha256_LoadWords ROUND_CONSTANTS, RoundHigh, RoundLow

'-------------------------------------------------------------------------------
' COMPRESS THE COMPLETE BLOCKS
'-------------------------------------------------------------------------------
    'Find the bytes of Data, whatever its lower bound
        ByteCount = LCR_API_Sha256_CountBytes(Data)
        If ByteCount > 0 Then
            FirstIndex = LBound(Data)
        End If
    'Hash every complete block where it lies, without copying Data
        FullBlocks = ByteCount \ BLOCK_BYTES
        For BlockIndex = 0 To FullBlocks - 1
            LCR_API_Sha256_CompressBlock Data, FirstIndex + BlockIndex * BLOCK_BYTES, _
                StateHigh, StateLow, RoundHigh, RoundLow, ScheduleHigh, ScheduleLow
        Next BlockIndex

'-------------------------------------------------------------------------------
' PAD AND COMPRESS THE LAST BLOCKS
'-------------------------------------------------------------------------------
    'Copy the bytes after the complete blocks
        TailLength = ByteCount - FullBlocks * BLOCK_BYTES
        For ByteIndex = 0 To TailLength - 1
            Tail(ByteIndex) = Data(FirstIndex + FullBlocks * BLOCK_BYTES + ByteIndex)
        Next ByteIndex
    'Append the single 1 bit; the zero bytes are already there
        Tail(TailLength) = &H80
    'Use a second block when the length field does not fit after the bit
        If TailLength < BLOCK_BYTES - LENGTH_BYTES Then
            TailBytes = BLOCK_BYTES
        Else
            TailBytes = 2 * BLOCK_BYTES
        End If
    'Write the length in bits as a 64-bit big-endian number
        BitCount = CDbl(ByteCount) * 8#
        For ByteIndex = TailBytes - 1 To TailBytes - LENGTH_BYTES Step -1
            Tail(ByteIndex) = CByte(BitCount - Int(BitCount / 256#) * 256#)
            BitCount = Int(BitCount / 256#)
        Next ByteIndex
    'Compress the padded block or blocks
        For BlockIndex = 0 To TailBytes \ BLOCK_BYTES - 1
            LCR_API_Sha256_CompressBlock Tail, BlockIndex * BLOCK_BYTES, _
                StateHigh, StateLow, RoundHigh, RoundLow, ScheduleHigh, ScheduleLow
        Next BlockIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Write the eight words of the hash value in order, four digits per half
        For BlockIndex = 0 To 7
            Digest = Digest & Right$("000" & Hex$(StateHigh(BlockIndex)), 4) & _
                Right$("000" & Hex$(StateLow(BlockIndex)), 4)
        Next BlockIndex
        LCR_API_Sha256_HashBytes = LCase$(Digest)

End Function

'
'-------------------------------------------------------------------------------
'
'                                 COMPRESSION
'
'-------------------------------------------------------------------------------
'

Private Sub LCR_API_Sha256_CompressBlock( _
    ByRef Bytes() As Byte, _
    ByVal Offset As Long, _
    ByRef StateHigh() As Long, _
    ByRef StateLow() As Long, _
    ByRef RoundHigh() As Long, _
    ByRef RoundLow() As Long, _
    ByRef ScheduleHigh() As Long, _
    ByRef ScheduleLow() As Long)
'
'-------------------------------------------------------------------------------
'                          COMPRESS ONE MESSAGE BLOCK
'-------------------------------------------------------------------------------
' PURPOSE
'   Updates the hash value with one 64-byte block, as section 6.2.2 of
'   FIPS 180-4 describes
'
' WHY THIS EXISTS
'   The complete blocks of the message and its padded last blocks go
'   through the same compression; one procedure serves both
'
' INPUTS
'   Bytes
'     The array that holds the block; read only
'
'   Offset
'     Index in Bytes of the first byte of the block; the block is the 64
'     bytes from Offset
'
'   StateHigh
'     High halves of the eight words of the hash value, updated in place
'     (output)
'
'   StateLow
'     Low halves of the same words, updated in place (output)
'
'   RoundHigh
'     High halves of the 64 constants K; read only
'
'   RoundLow
'     Low halves of the 64 constants K; read only
'
'   ScheduleHigh
'     A 64-element work array, overwritten: high halves of the schedule W
'
'   ScheduleLow
'     A 64-element work array, overwritten: low halves of the schedule W
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Prepares the message schedule, runs the 64 rounds on the working
'   variables a to h, then adds them to the hash value modulo 2^32
'
' ERROR POLICY
'   None: the caller passes a block that lies inside Bytes
'
' DEPENDENCIES
'   None
'
' NOTES
'   Every half is kept from 0 to 65535. For a word of halves (Hi, Lo) and a
'   rotation right by n below 16, with p = 2^n and q = 2^(16 - n):
'
'       new Lo = (Lo \ p) Or ((Hi And (p - 1)) * q)
'       new Hi = (Hi \ p) Or ((Lo And (p - 1)) * q)
'
'   A rotation by n of 16 or more is the rotation by n - 16 of the word
'   with its halves swapped; a shift right by n leaves Hi \ p as the new
'   Hi. The comment above each expression names the rotation or shift of
'   the standard that it writes out. A sum of up to five halves is below
'   2^19, so each addition is done on the halves and the carry of the low
'   half (\ 65536) is added to the high half before both are masked
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "LCR_API_Sha256.LCR_API_Sha256_CompressBlock"

    Dim WordIndex       As Long     'Index t of the schedule and of the round
    Dim Position        As Long     'Index in Bytes of the word being read
    Dim XHigh           As Long     'High half of the word being rotated
    Dim XLow            As Long     'Low half of the word being rotated
    Dim SHigh           As Long     'High half of a sigma or capital sigma
    Dim SLow            As Long     'Low half of a sigma or capital sigma
    Dim T1High          As Long     'High half of T1, or of a schedule sum
    Dim T1Low           As Long     'Low half of T1, or of a schedule sum
    Dim T2High          As Long     'High half of T2
    Dim T2Low           As Long     'Low half of T2
    Dim AHigh           As Long     'Working variable a, high half
    Dim ALow            As Long     'Working variable a, low half
    Dim BHigh           As Long     'Working variable b, high half
    Dim BLow            As Long     'Working variable b, low half
    Dim CHigh           As Long     'Working variable c, high half
    Dim CLow            As Long     'Working variable c, low half
    Dim DHigh           As Long     'Working variable d, high half
    Dim DLow            As Long     'Working variable d, low half
    Dim EHigh           As Long     'Working variable e, high half
    Dim ELow            As Long     'Working variable e, low half
    Dim FHigh           As Long     'Working variable f, high half
    Dim FLow            As Long     'Working variable f, low half
    Dim GHigh           As Long     'Working variable g, high half
    Dim GLow            As Long     'Working variable g, low half
    Dim HHigh           As Long     'Working variable h, high half
    Dim HLow            As Long     'Working variable h, low half

'-------------------------------------------------------------------------------
' PREPARE THE MESSAGE SCHEDULE
'-------------------------------------------------------------------------------
    'Read the sixteen words of the block, big-endian
        Position = Offset
        For WordIndex = 0 To 15
            ScheduleHigh(WordIndex) = Bytes(Position) * 256& + Bytes(Position + 1)
            ScheduleLow(WordIndex) = Bytes(Position + 2) * 256& + Bytes(Position + 3)
            Position = Position + 4
        Next WordIndex
    'Expand them to 64 words: W(t) = s1(W(t-2)) + W(t-7) + s0(W(t-15)) + W(t-16)
        For WordIndex = 16 To 63
            'Small sigma 0 of W(t-15): ROTR 7 Xor ROTR 18 Xor SHR 3
            XHigh = ScheduleHigh(WordIndex - 15)
            XLow = ScheduleLow(WordIndex - 15)
            SLow = ((XLow \ 128) Or ((XHigh And 127) * 512)) Xor _
                ((XHigh \ 4) Or ((XLow And 3) * 16384)) Xor _
                ((XLow \ 8) Or ((XHigh And 7) * 8192))
            SHigh = ((XHigh \ 128) Or ((XLow And 127) * 512)) Xor _
                ((XLow \ 4) Or ((XHigh And 3) * 16384)) Xor _
                (XHigh \ 8)
            T1Low = SLow + ScheduleLow(WordIndex - 16) + ScheduleLow(WordIndex - 7)
            T1High = SHigh + ScheduleHigh(WordIndex - 16) + ScheduleHigh(WordIndex - 7)
            'Small sigma 1 of W(t-2): ROTR 17 Xor ROTR 19 Xor SHR 10
            XHigh = ScheduleHigh(WordIndex - 2)
            XLow = ScheduleLow(WordIndex - 2)
            SLow = ((XHigh \ 2) Or ((XLow And 1) * 32768)) Xor _
                ((XHigh \ 8) Or ((XLow And 7) * 8192)) Xor _
                ((XLow \ 1024) Or ((XHigh And 1023) * 64))
            SHigh = ((XLow \ 2) Or ((XHigh And 1) * 32768)) Xor _
                ((XLow \ 8) Or ((XHigh And 7) * 8192)) Xor _
                (XHigh \ 1024)
            T1Low = T1Low + SLow
            T1High = T1High + SHigh + T1Low \ HALF_BASE
            ScheduleLow(WordIndex) = T1Low And HALF_MASK
            ScheduleHigh(WordIndex) = T1High And HALF_MASK
        Next WordIndex

'-------------------------------------------------------------------------------
' RUN THE ROUNDS
'-------------------------------------------------------------------------------
    'Start from the current hash value
        AHigh = StateHigh(0)
        ALow = StateLow(0)
        BHigh = StateHigh(1)
        BLow = StateLow(1)
        CHigh = StateHigh(2)
        CLow = StateLow(2)
        DHigh = StateHigh(3)
        DLow = StateLow(3)
        EHigh = StateHigh(4)
        ELow = StateLow(4)
        FHigh = StateHigh(5)
        FLow = StateLow(5)
        GHigh = StateHigh(6)
        GLow = StateLow(6)
        HHigh = StateHigh(7)
        HLow = StateLow(7)
    'Run the 64 rounds of section 6.2.2, step 3
        For WordIndex = 0 To 63
            'Capital sigma 1 of e: ROTR 6 Xor ROTR 11 Xor ROTR 25
            SLow = ((ELow \ 64) Or ((EHigh And 63) * 1024)) Xor _
                ((ELow \ 2048) Or ((EHigh And 2047) * 32)) Xor _
                ((EHigh \ 512) Or ((ELow And 511) * 128))
            SHigh = ((EHigh \ 64) Or ((ELow And 63) * 1024)) Xor _
                ((EHigh \ 2048) Or ((ELow And 2047) * 32)) Xor _
                ((ELow \ 512) Or ((EHigh And 511) * 128))
            'T1 = h + capital sigma 1 + Ch(e, f, g) + K(t) + W(t)
            T1Low = HLow + SLow + ((ELow And FLow) Xor ((Not ELow) And GLow)) + _
                RoundLow(WordIndex) + ScheduleLow(WordIndex)
            T1High = HHigh + SHigh + ((EHigh And FHigh) Xor ((Not EHigh) And GHigh)) + _
                RoundHigh(WordIndex) + ScheduleHigh(WordIndex) + T1Low \ HALF_BASE
            T1Low = T1Low And HALF_MASK
            T1High = T1High And HALF_MASK
            'Capital sigma 0 of a: ROTR 2 Xor ROTR 13 Xor ROTR 22
            SLow = ((ALow \ 4) Or ((AHigh And 3) * 16384)) Xor _
                ((ALow \ 8192) Or ((AHigh And 8191) * 8)) Xor _
                ((AHigh \ 64) Or ((ALow And 63) * 1024))
            SHigh = ((AHigh \ 4) Or ((ALow And 3) * 16384)) Xor _
                ((AHigh \ 8192) Or ((ALow And 8191) * 8)) Xor _
                ((ALow \ 64) Or ((AHigh And 63) * 1024))
            'T2 = capital sigma 0 + Maj(a, b, c)
            T2Low = SLow + ((ALow And BLow) Xor (ALow And CLow) Xor (BLow And CLow))
            T2High = SHigh + ((AHigh And BHigh) Xor (AHigh And CHigh) Xor (BHigh And CHigh)) + _
                T2Low \ HALF_BASE
            T2Low = T2Low And HALF_MASK
            T2High = T2High And HALF_MASK
            'Shift the working variables: e = d + T1 and a = T1 + T2
            HHigh = GHigh
            HLow = GLow
            GHigh = FHigh
            GLow = FLow
            FHigh = EHigh
            FLow = ELow
            ELow = DLow + T1Low
            EHigh = (DHigh + T1High + ELow \ HALF_BASE) And HALF_MASK
            ELow = ELow And HALF_MASK
            DHigh = CHigh
            DLow = CLow
            CHigh = BHigh
            CLow = BLow
            BHigh = AHigh
            BLow = ALow
            ALow = T1Low + T2Low
            AHigh = (T1High + T2High + ALow \ HALF_BASE) And HALF_MASK
            ALow = ALow And HALF_MASK
        Next WordIndex

'-------------------------------------------------------------------------------
' UPDATE THE HASH VALUE
'-------------------------------------------------------------------------------
    'Add the working variables to the hash value, modulo 2^32
        LCR_API_Sha256_AddToWord StateHigh, StateLow, 0, AHigh, ALow
        LCR_API_Sha256_AddToWord StateHigh, StateLow, 1, BHigh, BLow
        LCR_API_Sha256_AddToWord StateHigh, StateLow, 2, CHigh, CLow
        LCR_API_Sha256_AddToWord StateHigh, StateLow, 3, DHigh, DLow
        LCR_API_Sha256_AddToWord StateHigh, StateLow, 4, EHigh, ELow
        LCR_API_Sha256_AddToWord StateHigh, StateLow, 5, FHigh, FLow
        LCR_API_Sha256_AddToWord StateHigh, StateLow, 6, GHigh, GLow
        LCR_API_Sha256_AddToWord StateHigh, StateLow, 7, HHigh, HLow

End Sub

Private Sub LCR_API_Sha256_AddToWord( _
    ByRef High() As Long, _
    ByRef Low() As Long, _
    ByVal Index As Long, _
    ByVal AddHigh As Long, _
    ByVal AddLow As Long)
'
'-------------------------------------------------------------------------------
'                            ADD A WORD MODULO 2^32
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds the word (AddHigh, AddLow) to the word at Index of the arrays
'   High and Low, modulo 2^32, carrying from the low half to the high half
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ADD
'-------------------------------------------------------------------------------
    'Add the low halves, carry into the high halves, keep 16 bits of each
        Low(Index) = Low(Index) + AddLow
        High(Index) = (High(Index) + AddHigh + Low(Index) \ HALF_BASE) And HALF_MASK
        Low(Index) = Low(Index) And HALF_MASK

End Sub

'
'-------------------------------------------------------------------------------
'
'                                   HELPERS
'
'-------------------------------------------------------------------------------
'

Private Sub LCR_API_Sha256_LoadWords( _
    ByVal HexWords As String, _
    ByRef High() As Long, _
    ByRef Low() As Long)
'
'-------------------------------------------------------------------------------
'                    LOAD WORDS FROM THEIR HEXADECIMAL TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Fills High and Low, from index 0, with the halves of the words written
'   in HexWords: eight hexadecimal digits and one space per word
'
' WHY THIS EXISTS
'   VBA has no constant arrays, and a hexadecimal literal of &H8000 or more
'   without a type suffix is a negative Integer; text avoids both
'
' INPUTS
'   HexWords
'     Words of eight lower-case hexadecimal digits, each followed by one
'     space
'
'   High
'     Output: the high half of each word, from index 0; dimensioned by the
'     caller for every word
'
'   Low
'     Output: the low half of each word, from index 0
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads each word as two halves of four digits, most significant first
'
' ERROR POLICY
'   None: the text is one of the module's constants
'
' DEPENDENCIES
'   None
'
' NOTES
'   The constants stay in the module as FIPS 180-4 prints them, so that
'   they can be compared with the standard digit for digit. Val is not
'   used: it reads "&H8000" and above as negative Integers
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "LCR_API_Sha256.LCR_API_Sha256_LoadWords"

    Dim WordIndex   As Long     'Word being loaded
    Dim DigitIndex  As Long     'Digit of the word, from 1 to 8
    Dim Digit       As Long     'Value of that digit
    Dim HalfValue   As Long     'Half word being built

'-------------------------------------------------------------------------------
' LOAD
'-------------------------------------------------------------------------------
    'Read each word as two halves of four digits
        For WordIndex = 0 To Len(HexWords) \ 9 - 1
            HalfValue = 0
            For DigitIndex = 1 To 8
                Digit = InStr(1, "0123456789abcdef", _
                    Mid$(HexWords, WordIndex * 9 + DigitIndex, 1), vbBinaryCompare) - 1
                HalfValue = HalfValue * 16 + Digit
                If DigitIndex = 4 Then
                    High(WordIndex) = HalfValue
                    HalfValue = 0
                End If
            Next DigitIndex
            Low(WordIndex) = HalfValue
        Next WordIndex

End Sub

Private Function LCR_API_Sha256_CountBytes( _
    ByRef Data() As Byte) As Long
'
'-------------------------------------------------------------------------------
'                          COUNT THE BYTES OF AN ARRAY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of elements of Data: 0 for an empty array and for
'   one that was never dimensioned
'
' ERROR POLICY
'   UBound raises error 9 for an array that was never dimensioned; that
'   one statement is checked and the error is the answer
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Count   As Long     'Elements found

'-------------------------------------------------------------------------------
' COUNT
'-------------------------------------------------------------------------------
    'Read the bounds, treating an undimensioned array as empty
        On Error Resume Next
        Count = UBound(Data) - LBound(Data) + 1
        If Err.Number <> 0 Then
            Count = 0
        End If
        On Error GoTo 0
    'Report an empty array as zero bytes
        If Count < 0 Then
            Count = 0
        End If
        LCR_API_Sha256_CountBytes = Count

End Function
