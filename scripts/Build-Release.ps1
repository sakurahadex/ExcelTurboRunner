#Requires -Version 7.0
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$root = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$out = Join-Path $root 'bin/ReleaseV1'
# Keep an existing release intact, including its checksum file.
if (Test-Path -LiteralPath (Join-Path $out 'SHA256SUMS.txt')) {
    $out = Join-Path $out 'Final'
}
$names = @('Lite','Portable')
$files = @($names | ForEach-Object { "ExcelTurboRunner-v1.0.0-$_-win-x64.zip" })
foreach ($item in ($files + 'SHA256SUMS.txt')) {
    if (Test-Path -LiteralPath (Join-Path $out $item)) { throw "Existing release file $item. Archive it first." }
}
New-Item -Type Directory -Force -Path $out | Out-Null
$stage = Join-Path $root ("bin/ReleaseStages/" + [Guid]::NewGuid().ToString('N'))
New-Item -Type Directory -Path $stage | Out-Null
$docs = @('LICENSE','README.md','README.zh-CN.md','THIRD-PARTY-NOTICES.md')
$guides = @('docs/USER_GUIDE.md','docs/USER_GUIDE.zh-CN.md')
$expected = $docs + $guides + @('ExcelTurboRunner.exe','ExcelTurboRunner.dll','ExcelTurboRunner.deps.json',
    'ExcelTurboRunner.runtimeconfig.json','CommunityToolkit.Mvvm.dll','OpenMcdf.dll')
Push-Location -LiteralPath $root
try {
    $sums = foreach ($kind in $names) {
        $portable = $kind -eq 'Portable'
        $folder = Join-Path $stage $kind
        $archive = Join-Path $stage $files[$names.IndexOf($kind)]
        $build = Join-Path $stage "build-$kind"
        dotnet publish ExcelTurboRunner.csproj -c Release -r win-x64 --self-contained $portable.ToString().ToLowerInvariant() -o $folder --artifacts-path $build -p:PublishSingleFile=false -p:DebugType=None -p:DebugSymbols=false -p:Deterministic=true "-p:PathMap=$root=/src" | Out-Host
        if ($LASTEXITCODE -ne 0) { throw "Publish failed for $kind" }
        foreach ($doc in $docs) { Copy-Item -LiteralPath $doc -Destination $folder }
        $manuals = New-Item -ItemType Directory (Join-Path $folder 'docs')
        foreach ($guide in $guides) { Copy-Item -LiteralPath $guide -Destination $manuals.FullName }
        $manifest = Get-Content -Raw -LiteralPath (Join-Path $folder 'ExcelTurboRunner.deps.json') | ConvertFrom-Json
        $libs = $manifest.libraries.PSObject.Properties
        $deps = @($libs | Where-Object { $_.Value.type -eq 'package' } | ForEach-Object Name)
        if (Compare-Object @('CommunityToolkit.Mvvm/8.4.2','OpenMcdf/3.4.0') $deps) {
            Write-Host 'STOP. Review unrecognized dependencies and notices.' -ForegroundColor Red
            throw "Inventory changed $deps"
        }
        if ($portable) {
            $notices = New-Item -Type Directory (Join-Path $folder 'runtime-notices')
            $assets = Get-ChildItem $build -Recurse -Filter project.assets.json | Select-Object -First 1
            $roots = (Get-Content $assets.FullName -Raw | ConvertFrom-Json -AsHashtable).packageFolders.Keys
            foreach ($pack in @('Microsoft.NETCore.App.Runtime.win-x64','Microsoft.WindowsDesktop.App.Runtime.win-x64')) {
                $key = @($libs.Name | Where-Object { $_ -like "runtimepack.$pack/*" })
                if ($key.Count -ne 1) { throw "Missing runtime pack $pack" }
                $version = $key[0].Split('/')[-1]
                $location = $roots | ForEach-Object { Join-Path $_ "$pack/$version" } | Where-Object { Test-Path $_ } | Select-Object -First 1
                if (!$location) { throw "Missing license location for $pack" }
                $terms = @(Get-ChildItem -LiteralPath $location -File | Where-Object Name -Match '^(LICENSE|THIRD-PARTY-NOTICES)(\.TXT)?$')
                if (!$terms.Count) { throw "Missing licenses for $pack" }
                foreach ($term in $terms) {
                    Copy-Item -LiteralPath $term.FullName -Destination (Join-Path $notices.FullName "$pack-$version-$($term.Name)")
                }
            }
            foreach ($file in 'coreclr.dll','hostfxr.dll','PresentationFramework.dll') {
                if (!(Test-Path (Join-Path $folder $file))) { throw "Incomplete portable runtime $file" }
            }
        }
        $entries = Get-ChildItem $folder -Recurse -Force -File
        if ($entries.Where({ $_.Extension -eq '.pdb' }).Count) { throw 'PDB detected' }
        [IO.Compression.ZipFile]::CreateFromDirectory($folder,$archive,[IO.Compression.CompressionLevel]::Optimal,$false)
        $zip = [IO.Compression.ZipFile]::OpenRead($archive)
        try {
            $missing = @($expected | Where-Object { $null -eq $zip.GetEntry($_) })
            if ($missing.Count -or $zip.Entries.Where({$_.FullName -like '*.pdb'}).Count -or
                (!$portable -and $zip.Entries.Count -ne $expected.Count)) { throw "Invalid $kind archive" }
            Write-Host "$kind $($zip.Entries.Count) files, 0 PDB"
        } finally { $zip.Dispose() }
        $hash = (Get-FileHash -LiteralPath $archive -Algorithm SHA256).Hash.ToLowerInvariant()
        "$hash  $([IO.Path]::GetFileName($archive))"
    }
    $sums | Set-Content -LiteralPath (Join-Path $stage 'SHA256SUMS.txt') -Encoding ascii
    foreach ($item in ($files + 'SHA256SUMS.txt')) {
        [IO.File]::Move((Join-Path $stage $item),(Join-Path $out $item))
    }
    Write-Host "Output $out"
    $sums
} finally { Pop-Location }


