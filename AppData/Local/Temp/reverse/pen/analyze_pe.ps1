# WPS installer type identification (fast .NET string IndexOf, no 7z/innounp dependency)
# Pure ASCII source.
$file = "C:\Users\admin\AppData\Local\Temp\7ZipSfx.000\WPS365Edu_office_12.1.0.29670_xiezuo_5.57.0_x64_30.12013.exe"
$out  = "C:\Users\admin\AppData\Local\Temp\reverse\pen\wps_installer_type.txt"

$lines = New-Object System.Collections.Generic.List[string]
function wl($s) { $lines.Add($s) }

wl("=== WPS Education Edition Installer Type Identification ===")
wl("Target file: $file")
$len = (Get-Item $file).Length
wl("File size: $([Math]::Round($len / 1MB, 2)) MB ($len bytes)")
wl("")

# ---------- PE header check ----------
wl("--- PE header check ---")
$fs = [System.IO.File]::OpenRead($file)
try {
    $hdr = New-Object byte[] 64
    $n = $fs.Read($hdr, 0, 64)
    $isMZ = ($n -ge 2 -and $hdr[0] -eq 0x4D -and $hdr[1] -eq 0x5A)
    wl("DOS header 'MZ' marker: $isMZ (first bytes 0x$($hdr[0].ToString('X2')) 0x$($hdr[1].ToString('X2')))")

    $peOff = [BitConverter]::ToUInt32($hdr, 0x3C)
    wl("PE header offset e_lfanew: 0x$($peOff.ToString('X8'))")

    $fs.Seek([long]$peOff, [System.IO.SeekOrigin]::Begin) | Out-Null
    $pesig = New-Object byte[] 4
    $fs.Read($pesig, 0, 4) | Out-Null
    $isPESig = ($pesig[0] -eq 0x50 -and $pesig[1] -eq 0x45 -and $pesig[2] -eq 0x00 -and $pesig[3] -eq 0x00)
    wl("PE signature 'PE\0\0': $isPESig")

    $fs.Seek([long]($peOff + 4), [System.IO.SeekOrigin]::Begin) | Out-Null
    $machine = New-Object byte[] 2
    $fs.Read($machine, 0, 2) | Out-Null
    $machineVal = [BitConverter]::ToUInt16($machine, 0)
    $machineName = switch ($machineVal) {
        0x14C { "x86 (32-bit)" }
        0x8664 { "x64 (64-bit)" }
        0xAA64 { "ARM64" }
        default { "unknown (0x$($machineVal.ToString('X4')))" }
    }
    wl("COFF machine type: $machineName")
} finally {
    $fs.Close()
}

wl("")

# ---------- Key string scan (chunked, .NET IndexOf per chunk) ----------
wl("--- Key string scan (chunked read, .NET IndexOf, 787MB) ---")

$enc = [System.Text.Encoding]::ASCII
$patterns = @(
    @{ Name="7zSFX";   Pattern="7zSFX";   Desc="7z SFX module marker (definitive)" }
    @{ Name="Inno";    Pattern="Inno Setup"; Desc="Inno Setup installer marker (definitive)" }
    @{ Name="NSIS";    Pattern="NSIS";    Desc="NSIS installer marker (definitive)" }
    @{ Name="Setup";   Pattern="Setup";   Desc="Setup string (weak)" }
    @{ Name="kernel32";Pattern="kernel32.dll"; Desc="system DLL reference (weak)" }
)

function Scan-Chunks {
    param([string]$Path, [int64]$ChunkSize = 32MB, [int]$Overlap = 1024)
    $fs = [System.IO.File]::OpenRead($Path)
    try {
        $fileLen = $fs.Length
        $pos = [int64]0
        $found = New-Object System.Collections.Generic.List[pscustomobject]
        $tail = ""
        while ($pos -lt $fileLen) {
            $remain = $fileLen - $pos
            $read = [math]::min($ChunkSize, $remain)
            $buf = New-Object byte[] $read
            $n = $fs.Read($buf, 0, $read)
            if ($n -le 0) { break }
            $chunkStr = $enc.GetString($buf, 0, $n)
            $searchStr = $tail + $chunkStr
            $searchStart = [math]::max(0, $searchStr.Length - $chunkStr.Length - $Overlap)
            foreach ($p in $patterns) {
                $idx = $searchStr.IndexOf($p.Pattern, $searchStart)
                while ($idx -ge 0) {
                    $absPos = $pos - ($tail.Length - $idx)
                    if ($absPos -lt 0) { $absPos = 0 }
                    $found.Add([pscustomobject]@{ Name=$p.Name; Desc=$p.Desc; Pos=$absPos; Hex="0x" + $absPos.ToString('X8') })
                    $idx = $searchStr.IndexOf($p.Pattern, $idx + 1)
                }
            }
            $tail = $chunkStr.Substring([math]::max(0, $chunkStr.Length - $Overlap))
            $pos += [int64]$n
        }
        return $found
    } finally {
        $fs.Close()
    }
}

wl("Scanning key strings (fast .NET IndexOf per chunk)...")
$found = Scan-Chunks $file

# Dedup and sort by position
$uniq = @()
$seen = New-Object System.Collections.Generic.HashSet[string]
foreach ($f in ($found | Sort-Object Pos)) {
    $key = $f.Name + "|" + $f.Pos
    if ($seen.Contains($key)) { continue }
    $seen.Add($key) | Out-Null
    $uniq += $f
}

if ($uniq.Count -eq 0) {
    wl("No known installer marker strings detected in the file.")
} else {
    wl("Detected markers:")
    foreach ($f in $uniq) {
        wl("  [$($f.Name)] $($f.Hex) - $($f.Desc)")
    }
}

wl("")

# ---------- Targeted full 7z magic check (first 64 MB only, byte-level) ----------
wl("--- Targeted full 7z magic check (0x37 0x7A 0xBC 0xAF 0x27 0x1C, first 64MB) ---")
$fullMagic = (0x37,0x7A,0xBC,0xAF,0x27,0x1C)
$magicFound = $false
$magicPos = -1
$fs2 = [System.IO.File]::OpenRead($file)
try {
    $scanLen = [math]::min([int64]64MB, $fs2.Length)
    $buf = New-Object byte[] 4096
    $pos = [int64]0
    while ($pos -lt $scanLen) {
        $remain = $scanLen - $pos
        $read = [math]::min($buf.Length, $remain)
        $n = $fs2.Read($buf, 0, $read)
        if ($n -le 0) { break }
        # find 0x37 0x7A in this chunk, then verify full magic
        for ($i = 0; $i -lt $n - 1; $i++) {
            if ($buf[$i] -eq 0x37 -and $buf[$i + 1] -eq 0x7A) {
                # verify bytes 2-5: BC AF 27 1C
                if ($i + 5 -lt $n) {
                    if ($buf[$i+2] -eq 0xBC -and $buf[$i+3] -eq 0xAF -and $buf[$i+4] -eq 0x27 -and $buf[$i+5] -eq 0x1C) {
                        $magicFound = $true
                        $magicPos = $pos + $i
                        break
                    }
                } else {
                    # need to read more bytes to verify
                }
            }
        }
        if ($magicFound) { break }
        $pos += [int64]$n
    }
} finally {
    $fs2.Close()
}
if ($magicFound) {
    wl("Full 7z archive magic found at offset 0x$($magicPos.ToString('X8'))")
} else {
    wl("Full 7z archive magic NOT found in first 64MB (no definitive 7z archive header).")
}

wl("")

# ---------- Conclusion ----------
wl("--- Type conclusion ---")
$has7zSFX   = ($uniq | Where-Object { $_.Name -eq "7zSFX" }).Count -gt 0
$hasInno    = ($uniq | Where-Object { $_.Name -eq "Inno" }).Count -gt 0
$hasNSIS    = ($uniq | Where-Object { $_.Name -eq "NSIS" }).Count -gt 0

$conclusion = "unknown / undetermined"
$basis = ""

if ($has7zSFX) {
    $conclusion = "7z SFX (self-extracting)"
    $basis = "Definitive '7zSFX' module marker detected. Recommend `7z x -o<outdir>` for extraction."
} elseif ($hasInno) {
    $conclusion = "Inno Setup"
    $basis = "Definitive 'Inno Setup' marker detected. Recommend innounp for extraction, or try `7z x`."
} elseif ($hasNSIS) {
    $conclusion = "NSIS"
    $basis = "Definitive 'NSIS' marker detected. Recommend `7z x` for direct extraction."
} elseif ($magicFound) {
    $conclusion = "7z archive (embedded)"
    $basis = "Full 7z archive magic detected but no 7zSFX module marker; may contain embedded 7z data."
} elseif ($isPE -and $isPESig) {
    $conclusion = "PE executable (no clear installer marker match)"
    $basis = "File is a valid PE but no known installer marker string matched. May be a custom installer or obfuscated."
} else {
    $conclusion = "not a PE file"
    $basis = "No MZ/PE header signature."
}

wl("Conclusion: $conclusion")
wl("Basis: $basis")
wl("")
wl("Recommended next steps:")
if ($conclusion -eq "7z SFX (self-extracting)") {
    wl("  1) 7z x ""<target file>"" -o""C:\Users\admin\AppData\Local\Temp\reverse\pen\wps_extracted\""")
    wl("  2) Look for wpp.exe / wps.exe / et.exe under wps_extracted\")
} elseif ($conclusion -eq "Inno Setup") {
    wl("  1) innounp -x ""<target file>"" -d""C:\...\wps_extracted\"" (if innounp missing, try `7z x`)")
    wl("  2) Or use installer non-install flags like /NOICONS /DIR=... /SILENT")
} elseif ($conclusion -eq "NSIS") {
    wl("  1) 7z x ""<target file>"" -o""C:\...\wps_extracted\""")
} else {
    wl("  1) 7z and innounp are unavailable in this environment.")
    wl("  2) Try .NET-based PE resource parsing or manual extraction commands.")
    wl("  3) Manual: 7z x ""<target file>"" -o""<outdir>"" (after installing 7-Zip)")
}

$lines | Out-File -FilePath $out -Encoding utf8
Write-Host "Written: $out"
$lines | ForEach-Object { Write-Host $_ }
