Attribute VB_Name = "SHA256"
'SHA-256-VBA
'Módulo para utilizar SHA-256 pelo VBA
'Como utilizar?
'No VBA ou na propria célula "=SHA256VBA(texto)"

'Função SHA256 em VBA
Function SHA256VBA(texto As String) As String
    Dim bits As String
    Dim padded As String
    Dim blocos As Variant
    Dim H As Variant
    Dim i As Long
    Dim W16 As Variant
    Dim W As Variant
    Dim estadoBloco As Variant
    
    'Pré-processamento
    bits = TextoParaBits(texto) 'Transforma o texto em bits
    padded = PaddingSHA256(bits) 'Preenchimento para calculos
    blocos = DividirEmBlocos512(padded) 'Divisão por blocos
    
    'Estado inicial
    H = EstadoInicial()
    
    'Processa cada bloco
    For i = 0 To UBound(blocos)
        W16 = BlocoParaW16(blocos(i))
        W = ExpandirW(W16)
        estadoBloco = ProcessarBloco(W, H)
        H = AtualizarEstado(H, estadoBloco)
    Next i
    
    'Hash final
    SHA256VBA = EstadoParaHashHex(H)
End Function

'SHA256-FUNÇÃO 1: CONVERTER PARA BITS
Private Function TextoParaBits(ByVal texto As String) As String
    Dim i As Long
    Dim ascii As Integer
    Dim binario As String
    
    For i = 1 To Len(texto)
        ascii = Asc(Mid$(texto, i, 1))
        binario = binario & Right$("00000000" & DecParaBin8(ascii), 8)
    Next i
    
    TextoParaBits = binario
End Function

'SHA256-FUNÇÃO 2: PADDING
Private Function PaddingSHA256(ByVal bitsMensagem As String) As String
    Dim tamanhoOriginal As Double
    Dim bits As String
    Dim zerosNecessarios As Long
    
    'Tamanho original em bits
    tamanhoOriginal = Len(bitsMensagem)
    
    '1 Adiciona o bit 1
    bits = bitsMensagem & "1"
    
    '2 Calcula quantos zeros precisam ser adicionados
    zerosNecessarios = (448 - (Len(bits) Mod 512))
    If zerosNecessarios < 0 Then zerosNecessarios = zerosNecessarios + 512
    
    bits = bits & String(zerosNecessarios, "0")
    
    '3 Adiciona o tamanho original em 64 bits
    bits = bits & DecParaBin64(tamanhoOriginal)
    
    PaddingSHA256 = bits
End Function

'SHA256-FUNÇÃO 3: DIVISÃO EM BLOCOS DE 512
Private Function DividirEmBlocos512(ByVal bitsMensagem As String) As Variant
    Dim totalBlocos As Long
    Dim i As Long
    Dim blocos() As String
    
    totalBlocos = Len(bitsMensagem) \ 512
    ReDim blocos(0 To totalBlocos - 1)
    
    For i = 0 To totalBlocos - 1
        blocos(i) = Mid$(bitsMensagem, i * 512 + 1, 512)
    Next i
    
    DividirEmBlocos512 = blocos
End Function

'SHA256-FUNÇÃO 4: Palavras de 32 bits (W[0..15])
Private Function BlocoParaW16(ByVal bloco512 As String) As Variant
    Dim W(0 To 15) As String
    Dim i As Long
    
    For i = 0 To 15
        W(i) = Mid$(bloco512, i * 32 + 1, 32)
    Next i
    
    BlocoParaW16 = W
End Function

'SHA256-FUNÇÃO 4: Expandir W(0..63)
Private Function ExpandirW(ByVal W16 As Variant) As Variant
    Dim W(0 To 63) As String
    Dim i As Long
    
    ' Copia W(0..15)
    For i = 0 To 15
        W(i) = W16(i)
    Next i
    
    ' Gera W(16..63)
    For i = 16 To 63
        W(i) = AddMod32(AddMod32(Sigma1(W(i - 2)), W(i - 7)), AddMod32(Sigma0(W(i - 15)), W(i - 16)))
    Next i
    
    ExpandirW = W
End Function

'SHA256-FUNÇÃO 4: Loop principal (64 rodadas)
Private Function ProcessarBloco(ByVal W As Variant, ByVal H As Variant) As Variant
    Dim a As String, b As String, c As String, d As String
    Dim e As String, F As String, G As String, Hh As String
    Dim T1 As String, T2 As String
    Dim K As Variant
    Dim i As Long
    
    K = ConstantesK()
    
    a = H(0): b = H(1): c = H(2): d = H(3)
    e = H(4): F = H(5): G = H(6): Hh = H(7)
    
    For i = 0 To 63
        T1 = AddMod32(AddMod32(AddMod32(AddMod32(Hh, BigSigma1(e)), Ch(e, F, G)), K(i)), W(i))
        T2 = AddMod32(BigSigma0(a), Maj(a, b, c))
        
        Hh = G
        G = F
        F = e
        e = AddMod32(d, T1)
        d = c
        c = b
        b = a
        a = AddMod32(T1, T2)
    Next i
    
    ProcessarBloco = Array(a, b, c, d, e, F, G, Hh)
End Function

'Conversão final para hexadecimal
Private Function EstadoParaHashHex(ByVal H As Variant) As String
    Dim i As Long
    Dim hashHex As String
    
    For i = 0 To 7
        hashHex = hashHex & Bin32ParaHex(H(i))
    Next i
    
    EstadoParaHashHex = hashHex
End Function

'FUNÇÕES AUXILIARES

'Sub função, converter para binário (8 bits)
Private Function DecParaBin8(ByVal valor As Integer) As String
    Dim resultado As String
    Do While valor > 0
        resultado = (valor Mod 2) & resultado
        valor = valor \ 2
    Loop
    DecParaBin8 = resultado
End Function

'Sub função, converter para binário (64 bits)
Private Function DecParaBin64(ByVal valor As Double) As String
    Dim resultado As String
    
    Do While valor > 0
        resultado = CStr(valor Mod 2) & resultado
        valor = Fix(valor / 2)
    Loop
    
    DecParaBin64 = Right$("0000000000000000000000000000000000000000000000000000000000000000" & resultado, 64)
End Function

'Sub função, auxiliares de bits (32bits)
Private Function RotR(ByVal bits As String, ByVal n As Long) As String
    RotR = Right$(bits, n) & Left$(bits, Len(bits) - n)
End Function
Private Function Shr(ByVal bits As String, ByVal n As Long) As String
    Shr = String(n, "0") & Left$(bits, Len(bits) - n)
End Function
Private Function XorBits(ByVal a As String, ByVal b As String) As String
    Dim i As Long, r As String
    For i = 1 To Len(a)
        r = r & IIf(Mid$(a, i, 1) = Mid$(b, i, 1), "0", "1")
    Next i
    XorBits = r
End Function
Private Function Sigma0(ByVal bits As String) As String
    Sigma0 = XorBits(XorBits(RotR(bits, 7), RotR(bits, 18)), Shr(bits, 3))
End Function
Private Function Sigma1(ByVal bits As String) As String
    Sigma1 = XorBits(XorBits(RotR(bits, 17), RotR(bits, 19)), Shr(bits, 10))
End Function

'Sub função, Soma modulo 2^32 (bits - bits)
Private Function AddMod32(ByVal a As String, ByVal b As String, Optional ByVal c As String = "", Optional ByVal d As String = "", Optional ByVal e As String = "") As String
    Dim i As Long, carry As Integer
    Dim r As String
    
    For i = 32 To 1 Step -1
        Dim s As Integer
        s = Val(Mid$(a, i, 1)) + Val(Mid$(b, i, 1)) + carry
        r = (s Mod 2) & r
        carry = s \ 2
    Next i
    
    AddMod32 = r
End Function

'Registradores iniciais (H0..H7)
Private Function EstadoInicial() As Variant
    EstadoInicial = Array( _
        "01101010000010011110011001100111", "10111011011001111010111010000101", _
        "00111100011011101111001101110010", "10100101010011111111010100111010", _
        "01010001000011100101001001111111", "10011011000001010110100010001100", _
        "00011111100000111101100110101011", "01011011111000001100110100011001")
End Function

'Constantes
Private Function ConstantesK() As Variant
    ConstantesK = Array( _
        "01000010100010100010111110011000", "01110001001101110100010010010001", "10110101110000001111101111001111", "11101001101101011101101110100101", _
        "00111001010101101100001001011011", "01011001111100010001000111110001", "10010010001111111000001010100100", "10101011000111000101111011010101", _
        "11011000000001111010101010011000", "00010010100000110101101100000001", "00100100001100011000010110111110", "01010101000011000111110111000011", _
        "01110010101111100101110101110100", "10000000110111101011000111111110", "10011011110111000000011010100111", "11000001100110111111000101110100", _
        "11100100100110110110100111000001", "11101111101111100100011110000110", "00001111110000011001110111000110", "00100100000011001010000111001100", _
        "00101101111010010010110001101111", "01001010011101001000010010101010", "01011100101100001010100111011100", "01110110111110011000100011011010", _
        "10011000001111100101000101010010", "10101000001100011100011001101101", "10110000000000110010011111001000", "10111111010110010111111111000111", _
        "11000110111000000000101111110011", "11010101101001111001000101000111", "00000110110010100110001101010001", "00010100001010010010100101100111", _
        "00100111101101110000101010000101", "00101110000110110010000100111000", "01001101001011000110110111111100", "01010011001110000000110100010011", _
        "01100101000010100111001101010100", "01110110011010100000101010111011", "10000001110000101100100100101110", "10010010011100100010110010000101", _
        "10100010101111111110100010100001", "10101000000110100110011001001011", "11000010010010111000101101110000", "11000111011011000101000110100011", _
        "11010001100100101110100000011001", "11010110100110010000011000100100", "11110100000011100011010110000101", "00010000011010101010000001110000", _
        "00011001101001001100000100010110", "00011110001101110110110000001000", "00100111010010000111011101001100", "00110100101100001011110010110101", _
        "00111001000111000000110010110011", "01001110110110001010101001001010", "01011011100111001100101001001111", "01101000001011100110111111110011", _
        "01110100100011111000001011101110", "01111000101001010110001101101111", "10000100110010000111100000010100", "10001100110001110000001000001000", _
        "10010000101111101111111111111010", "10100100010100000110110011101011", "10111110111110011010001111110111", "11000110011100010111100011110010")
End Function

'Funções Lógicas
Private Function Ch(x As String, y As String, z As String) As String
    Ch = XorBits(AndBits(x, y), AndBits(NotBits(x), z))
End Function
Private Function Maj(x As String, y As String, z As String) As String
    Maj = XorBits(XorBits(AndBits(x, y), AndBits(x, z)), AndBits(y, z))
End Function

'Auxiliares
Private Function AndBits(a As String, b As String) As String
    Dim i As Long, r As String
    For i = 1 To 32
        r = r & IIf(Mid$(a, i, 1) = "1" And Mid$(b, i, 1) = "1", "1", "0")
    Next i
    AndBits = r
End Function
Private Function NotBits(a As String) As String
    Dim i As Long, r As String
    For i = 1 To 32
        r = r & IIf(Mid$(a, i, 1) = "1", "0", "1")
    Next i
    NotBits = r
End Function

'Funções S0 e S1 (grandes)
Private Function BigSigma0(x As String) As String
    BigSigma0 = XorBits(XorBits(RotR(x, 2), RotR(x, 13)), RotR(x, 22))
End Function
Private Function BigSigma1(x As String) As String
    BigSigma1 = XorBits(XorBits(RotR(x, 6), RotR(x, 11)), RotR(x, 25))
End Function

'Função Soma de estados (H = H + bloco)
Private Function AtualizarEstado(H As Variant, blocoFinal As Variant) As Variant
    Dim i As Long
    Dim novoH(0 To 7) As String
    
    For i = 0 To 7
        novoH(i) = AddMod32(H(i), blocoFinal(i))
    Next i
    
    AtualizarEstado = novoH
End Function

'Converter Binário para Hexadecimal
Private Function Bin32ParaHex(ByVal bits As String) As String
    Dim i As Long
    Dim resultado As String
    
    If Len(bits) <> 32 Then
        Err.Raise 5, , "Bin32ParaHex: tamanho inválido"
    End If
    
    For i = 1 To 32 Step 4
        resultado = resultado & _
            LCase$(Right$("0" & Hex$(BinParaDec(Mid$(bits, i, 4))), 1))
    Next i
    
    Bin32ParaHex = resultado
End Function

'Auxiliar Binário
Private Function BinParaDec(ByVal bits As String) As Integer
    Dim i As Long, valor As Integer
    For i = 1 To Len(bits)
        valor = valor * 2 + Val(Mid$(bits, i, 1))
    Next i
    BinParaDec = valor
End Function
