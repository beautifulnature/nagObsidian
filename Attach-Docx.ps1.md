
```powershell title:"Attach-Docx.ps1"
Get-ChildItem -Path . -Filter *.pdf | ForEach-Object {
    $pdf  = $_.FullName
    $docx = Join-Path $_.DirectoryName ($_.BaseName + ".docx")

    # Remove only one trailing "p" from the base name
    $baseName = $_.BaseName
    if ($baseName.EndsWith("p")) {
        $baseName = $baseName.Substring(0, $baseName.Length - 1)
    }

    $out = Join-Path $_.DirectoryName ($baseName + ".pdf")
    $tmp = Join-Path $_.DirectoryName ($baseName + "_temp.pdf")

    if (Test-Path $docx) {
        if ($out -ieq $pdf) {
            Write-Warning "Skipping $($_.Name): final output name is the same as input."
            return
        }

        pdftk $pdf attach_files $docx output $tmp

        if (Test-Path $tmp) {
            if (Test-Path $out) { Remove-Item $out -Force }
            Move-Item $tmp $out
            Write-Host "Created: $out"
        }
    } else {
        Write-Warning "No matching DOCX for $($_.Name)"
    }
}
```