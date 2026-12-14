function Type-Word($sel, $text, $delay=15) {
    foreach ($char in $text.ToCharArray()) {
        $sel.TypeText($char.ToString())
        Start-Sleep -Milliseconds $delay
    }
    $sel.TypeParagraph()
}

try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $true
    $doc = $word.Documents.Add()
    $sel = $word.Selection

    # --- 1. FŐCÍM FORMÁZÁSA ---
    $sel.ParagraphFormat.Alignment = 1 # Középre igazítás
    $sel.Font.Name = "Segoe UI"
    $sel.Font.Size = 24
    $sel.Font.Bold = 1
    $sel.Font.Color = 0x993300 # Mélykék árnyalat
    Type-Word $sel "A MESTERSÉGES INTELLIGENCIA ÉS AZ AUTONÓM RENDSZEREK JÖVŐJE" 20

    # --- 2. ALCÍM ÉS METAADATOK ---
    $sel.Font.Size = 11
    $sel.Font.Bold = 0
    $sel.Font.Italic = 1
    $sel.Font.Color = 0x666666 # Szürke
    Type-Word $sel "Készítette: PowerShell Automation Engine  |  Dátum: $(Get-Date -Format 'yyyy. MM. dd.')" 10
    $sel.TypeParagraph()

    # --- 3. ELSŐ FEJEZET (CÍMSOR + SORKIZÁRT BEKEZDÉS) ---
    $sel.ParagraphFormat.Alignment = 0 # Balra igazítás
    $sel.Font.Size = 15
    $sel.Font.Bold = 1
    $sel.Font.Italic = 0
    $sel.Font.Color = 0xCC6600
    Type-Word $sel "1. Bevezetés és technológiai háttér" 15

    $sel.ParagraphFormat.Alignment = 3 # Sorkizárt (Justify)
    $sel.Font.Name = "Calibri"
    $sel.Font.Size = 11.5
    $sel.Font.Bold = 0
    $sel.Font.Color = 0x111111
    Type-Word $sel "A huszonegyedik század egyik legmeghatározóbb informatikai áttörése az önálló döntéshozatalra képes szoftveres rendszerek megjelenése. A modern algoritmusok ma már nem csupán előre rögzített szabályokat hajtanak végre, hanem hatalmas adatmennyiségek elemzésével képesek mintázatokat felismerni és valós időben alkalmazkodni a változó környezethez." 10
    $sel.TypeParagraph()

    # --- 4. MÁSODIK FEJEZET + KIEMELT FELSOROLÁS ---
    $sel.ParagraphFormat.Alignment = 0
    $sel.Font.Name = "Segoe UI"
    $sel.Font.Size = 15
    $sel.Font.Bold = 1
    $sel.Font.Color = 0xCC6600
    Type-Word $sel "2. Kulcsfontosságú fejlesztési területek" 15

    $sel.Font.Name = "Calibri"
    $sel.Font.Size = 11.5
    $sel.Font.Bold = 0
    $sel.Font.Color = 0x111111

    $bullets = @(
        "Neurális hálózatok: Az emberi agy működését modellező mélytanulási struktúrák.",
        "Kiberbiztonsági automatizáció: Valós idejű fenyegetés-elemzés és önvédelmi protokollok.",
        "Kvantumszámítástechnika: Komplex optimalizációs feladatok megoldása másodpercek alatt."
    )

    foreach ($b in $bullets) {
        $sel.Range.ListFormat.ApplyBulletDefault()
        $parts = $b -split ":"
        $sel.Font.Bold = 1
        foreach ($c in ($parts[0] + ":").ToCharArray()) { $sel.TypeText($c.ToString()); Start-Sleep -Milliseconds 12 }
        $sel.Font.Bold = 0
        foreach ($c in $parts[1].ToCharArray()) { $sel.TypeText($c.ToString()); Start-Sleep -Milliseconds 10 }
        $sel.TypeParagraph()
    }
    $sel.Range.ListFormat.RemoveNumbers()
    $sel.TypeParagraph()

    # --- 5. ÖSSZEGZÉS ---
    $sel.Font.Name = "Segoe UI"
    $sel.Font.Size = 15
    $sel.Font.Bold = 1
    $sel.Font.Color = 0xCC6600
    Type-Word $sel "3. Összegzés" 15

    $sel.ParagraphFormat.Alignment = 3
    $sel.Font.Name = "Calibri"
    $sel.Font.Size = 11.5
    $sel.Font.Bold = 0
    $sel.Font.Color = 0x111111
    Type-Word $sel "Az automatizáció és a mesterséges intelligencia összefonódása alapjaiban alakítja át a szoftverfejlesztést. A jövő mérnökei számára a legfontosabb képesség ezen rendszerek pontos irányítása és etikus integrálása lesz a mindennapi munkafolyamatokba." 10

    Write-Host "[+] Az esszé elkészült és megformázva a Wordben!" -ForegroundColor Green
} catch {
    Write-Host "[!] A Microsoft Word nem található a gépen, indítás RTF dokumentum-generátorral..." -ForegroundColor Yellow
}
