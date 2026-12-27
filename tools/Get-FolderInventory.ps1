<#
.SYNOPSIS
    Scan one or more folders and emit a CSV inventory suitable for the
    Information Architecture Workbook Generator.

.DESCRIPTION
    Walks each -Path (local or UNC) recursively and emits per-folder
    metrics in the schema the generator consumes natively:

        Name, Size, SizeBytes, Allocated, AllocatedBytes, Files,
        FilesImmediate, Folders, FoldersImmediate, Modified, Created,
        Accessed, PercentParent, Attribs, Depth, Type, Owner, FullPath,
        PathLen, NameLen

    Output CSV is UTF-8 with BOM (for Excel-safe opening). Cells that
    would otherwise begin with =, +, -, @, tab, or CR are prefixed with
    a tab so Excel treats them as literal strings (CSV formula-injection
    defense).

.PARAMETER Path
    One or more root folder paths. Accepts local paths (C:\Data), UNC
    paths (\\server\share\folder), or mapped drives. Pipeline-friendly:
    `Get-ChildItem -Directory` can feed into this script.

.PARAMETER OutputPath
    CSV file to write. Defaults to .\inventory.csv in the current
    working directory. Existing files are overwritten.

.PARAMETER SkipOwner
    Skip the Get-Acl call per folder. Faster on large shares, especially
    over slow links. Owner column will be empty.

.PARAMETER MaxDepth
    Maximum recursion depth. 0 = root only, 1 = root + immediate children.
    Default is unlimited (1024). Note that recursive counts (Files, Folders,
    SizeBytes) only aggregate what the walk actually visited — a shallow scan
    will undercount deep structures relative to a full scan.

.PARAMETER IncludeSystem
    Include folders Windows normally hides (System Volume Information,
    $RECYCLE.BIN). Off by default.

.PARAMETER FollowSymlinks
    Descend into symlink / junction / mount-point targets. Off by default
    so cyclic links cannot stall the walk and shared targets are not
    double-counted. Reparse-point folders are still counted in the
    parent's FoldersImmediate / Folders totals and are tagged with "L"
    in the Attribs column; they just do not produce their own output row.

.PARAMETER ClusterSize
    Bytes per allocation unit for the AllocatedBytes calculation. Default
    4096 (the NTFS default). Pass a different value only if the target
    volume uses a non-standard cluster size.

.EXAMPLE
    .\Get-FolderInventory.ps1 -Path C:\Data -OutputPath .\inventory.csv

.EXAMPLE
    .\Get-FolderInventory.ps1 -Path \\server\share\Dept, \\server\share\Legal

.EXAMPLE
    .\Get-FolderInventory.ps1 -Path C:\Shares -MaxDepth 2 -SkipOwner

.EXAMPLE
    Get-ChildItem C:\Shares -Directory | .\Get-FolderInventory.ps1 -OutputPath shares.csv

.NOTES
    Column reference:

        Name             - last path segment
        Size             - human-readable total size ("523 MB")
        SizeBytes        - recursive sum of file sizes (int64)
        Allocated        - human-readable cluster-rounded size
        AllocatedBytes   - recursive sum of ceil(file.Length / ClusterSize) * ClusterSize
        Files            - recursive file count
        FilesImmediate   - files directly in this folder
        Folders          - recursive subfolder count
        FoldersImmediate - subfolders directly in this folder
        Modified         - LastWriteTime  (yyyy-MM-dd HH:mm:ss)
        Created          - CreationTime   (yyyy-MM-dd HH:mm:ss)
        Accessed         - LastAccessTime (yyyy-MM-dd HH:mm:ss)
        PercentParent    - "12.34%" of parent folder's SizeBytes; blank for roots
        Attribs          - short attribute letters: D R H S A L C E X T O I P V
        Depth            - 0 for roots passed in, incremented per level
        Type             - "Folder" (reserved for future "Share", "Root" etc.)
        Owner            - Get-Acl .Owner; blank if -SkipOwner or ACL read fails
        FullPath         - original folder path (unmodified casing)
        PathLen          - FullPath string length
        NameLen          - Name string length

    Permission-denied folders are skipped with a warning; the script
    continues with siblings. Use -Verbose to see each skipped path.

    License: MIT. See LICENSE in the project root.
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory, ValueFromPipeline, ValueFromPipelineByPropertyName, Position = 0)]
    [Alias('FullName', 'PSPath')]
    [string[]]$Path,

    [string]$OutputPath = './inventory.csv',

    [switch]$SkipOwner,

    [ValidateRange(0, 1024)]
    [int]$MaxDepth = 1024,

    [switch]$IncludeSystem,

    [switch]$FollowSymlinks,

    [ValidateRange(1, 1048576)]
    [int]$ClusterSize = 4096
)

begin {
    $ErrorActionPreference = 'Stop'

    $script:results = [System.Collections.Generic.List[psobject]]::new()
    $script:scanned = 0
    $script:errored = [System.Collections.Generic.List[string]]::new()
    $script:startedAt = Get-Date
    $script:clusterSize = [int64]$ClusterSize

    $script:dangerousChars = @([char]'=', [char]'+', [char]'-', [char]'@', [char]9, [char]13)

    function Protect-CsvValue {
        param($Value)
        if ($null -eq $Value) { return '' }
        $s = [string]$Value
        if ($s.Length -gt 0 -and ($script:dangerousChars -contains $s[0])) {
            return "`t$s"
        }
        return $s
    }

    function Format-Bytes {
        param([int64]$Bytes)
        if ($Bytes -lt 0) { return '' }
        if ($Bytes -lt 1024) { return "$Bytes B" }
        $units = @('KB', 'MB', 'GB', 'TB', 'PB')
        $val = [double]$Bytes
        $u = -1
        do {
            $val = $val / 1024.0
            $u++
        } while ($val -ge 1024 -and $u -lt ($units.Count - 1))
        if ($val -ge 100) { return ('{0:n0} {1}' -f $val, $units[$u]) }
        if ($val -ge 10)  { return ('{0:n1} {1}' -f $val, $units[$u]) }
        return ('{0:n2} {1}' -f $val, $units[$u])
    }

    function Format-Attribs {
        param([System.IO.FileAttributes]$Attribs)
        $map = [ordered]@{
            Directory      = 'D'
            ReadOnly       = 'R'
            Hidden         = 'H'
            System         = 'S'
            Archive        = 'A'
            ReparsePoint   = 'L'
            Compressed     = 'C'
            Encrypted      = 'E'
            NoScrubData    = 'X'
            Temporary      = 'T'
            Offline        = 'O'
            NotContentIndexed = 'I'
            SparseFile     = 'P'
            IntegrityStream = 'V'
        }
        $out = ''
        foreach ($k in $map.Keys) {
            if ($Attribs.HasFlag([System.IO.FileAttributes]::$k)) {
                $out += $map[$k]
            }
        }
        return $out
    }

    function Test-HiddenSystemFolder {
        param($Item)
        if (-not $Item) { return $false }
        $name = $Item.Name
        if ($name -eq 'System Volume Information') { return $true }
        if ($name -eq '$RECYCLE.BIN') { return $true }
        return $false
    }

    function Measure-Folder {
        param(
            [Parameter(Mandatory)][string]$FolderPath,
            [Parameter(Mandatory)][int]$Depth
        )

        $script:scanned++
        if (($script:scanned % 25) -eq 0) {
            Write-Progress -Activity 'Scanning folders' -Status $FolderPath -PercentComplete -1
        }

        try {
            $items = @(Get-ChildItem -LiteralPath $FolderPath -Force -ErrorAction Stop)
        }
        catch {
            $script:errored.Add("$FolderPath - $($_.Exception.Message)") | Out-Null
            Write-Verbose "skip: $FolderPath - $($_.Exception.Message)"
            return [pscustomobject]@{
                SizeBytes      = [int64]0
                AllocatedBytes = [int64]0
                Files          = [int64]0
                Folders        = [int64]0
            }
        }

        $files = @($items | Where-Object { -not $_.PSIsContainer })
        $folders = @($items | Where-Object { $_.PSIsContainer })

        if (-not $IncludeSystem) {
            $folders = @($folders | Where-Object { -not (Test-HiddenSystemFolder $_) })
        }

        $immediateFiles = [int64]$files.Count
        $immediateFolders = [int64]$folders.Count

        $immediateSize = [int64]0
        $immediateAlloc = [int64]0
        foreach ($f in $files) {
            $len = [int64]$f.Length
            $immediateSize += $len
            if ($len -gt 0) {
                $immediateAlloc += [int64]([math]::Ceiling($len / [double]$script:clusterSize) * $script:clusterSize)
            }
        }

        $totalSize = $immediateSize
        $totalAlloc = $immediateAlloc
        $totalFiles = $immediateFiles
        $totalFolders = $immediateFolders

        if ($Depth -lt $MaxDepth) {
            foreach ($sub in $folders) {
                # Reparse points (symlinks, NTFS junctions, mount points) are
                # not followed by default: a self-referential junction would
                # loop forever, and a shared target would be double-counted
                # against every path that links to it. The link itself still
                # counts toward the parent's FoldersImmediate / Folders.
                if (-not $FollowSymlinks -and $sub.Attributes.HasFlag([System.IO.FileAttributes]::ReparsePoint)) {
                    Write-Verbose "skip-link: $($sub.FullName) (reparse point; use -FollowSymlinks to descend)"
                    continue
                }
                $child = Measure-Folder -FolderPath $sub.FullName -Depth ($Depth + 1)
                $totalSize += $child.SizeBytes
                $totalAlloc += $child.AllocatedBytes
                $totalFiles += $child.Files
                $totalFolders += $child.Folders
            }
        }

        $info = $null
        try { $info = Get-Item -LiteralPath $FolderPath -Force -ErrorAction Stop } catch { $info = $null }

        $owner = ''
        if (-not $SkipOwner) {
            try {
                $acl = Get-Acl -LiteralPath $FolderPath -ErrorAction Stop
                if ($acl -and $acl.Owner) { $owner = [string]$acl.Owner }
            }
            catch {
                $owner = ''
            }
        }

        $modified = ''; $created = ''; $accessed = ''; $attribs = ''; $name = ''
        if ($info) {
            $modified = $info.LastWriteTime.ToString('yyyy-MM-dd HH:mm:ss')
            $created  = $info.CreationTime.ToString('yyyy-MM-dd HH:mm:ss')
            $accessed = $info.LastAccessTime.ToString('yyyy-MM-dd HH:mm:ss')
            $attribs  = Format-Attribs -Attribs $info.Attributes
            $name     = $info.Name
            if (-not $name) { $name = Split-Path -Path $FolderPath -Leaf }
        }
        else {
            $name = Split-Path -Path $FolderPath -Leaf
        }

        $row = [pscustomobject]@{
            Name             = Protect-CsvValue $name
            Size             = Format-Bytes $totalSize
            SizeBytes        = $totalSize
            Allocated        = Format-Bytes $totalAlloc
            AllocatedBytes   = $totalAlloc
            Files            = $totalFiles
            FilesImmediate   = $immediateFiles
            Folders          = $totalFolders
            FoldersImmediate = $immediateFolders
            Modified         = $modified
            Created          = $created
            Accessed         = $accessed
            PercentParent    = ''
            Attribs          = $attribs
            Depth            = $Depth
            Type             = 'Folder'
            Owner            = Protect-CsvValue $owner
            FullPath         = Protect-CsvValue $FolderPath
            PathLen          = $FolderPath.Length
            NameLen          = $name.Length
        }

        $script:results.Add($row) | Out-Null

        return [pscustomobject]@{
            SizeBytes      = $totalSize
            AllocatedBytes = $totalAlloc
            Files          = $totalFiles
            Folders        = $totalFolders
        }
    }

    function Set-PercentParent {
        if ($script:results.Count -eq 0) { return }

        $byPath = @{}
        foreach ($r in $script:results) { $byPath[$r.FullPath] = $r }

        foreach ($r in $script:results) {
            $full = [string]$r.FullPath
            $parent = Split-Path -Path $full -Parent
            if ([string]::IsNullOrEmpty($parent)) { continue }
            if (-not $byPath.ContainsKey($parent)) { continue }
            $pSize = [int64]$byPath[$parent].SizeBytes
            if ($pSize -le 0) { continue }
            $pct = ([double]$r.SizeBytes / [double]$pSize) * 100.0
            $r.PercentParent = ('{0:n2}%' -f $pct)
        }
    }
}

process {
    foreach ($p in $Path) {
        if ([string]::IsNullOrWhiteSpace($p)) { continue }
        if (-not (Test-Path -LiteralPath $p -PathType Container)) {
            Write-Warning "Not a folder (skipping): $p"
            continue
        }
        Write-Verbose "Scanning root: $p"
        Measure-Folder -FolderPath $p -Depth 0 | Out-Null
    }
}

end {
    Write-Progress -Activity 'Scanning folders' -Completed

    if ($script:results.Count -eq 0) {
        Write-Warning 'No folders scanned - nothing to write.'
        return
    }

    Set-PercentParent

    # Serialize to CSV text ourselves so we can guarantee UTF-8 with BOM
    # and CRLF line endings across PowerShell 5.1 and 7+ (Export-Csv -Encoding
    # UTF8 keeps the BOM on 5.1 but drops it on 7, which breaks Excel column
    # detection for shares with non-ASCII paths).
    try {
        $csvLines = $script:results | ConvertTo-Csv -NoTypeInformation
        $text = ($csvLines -join "`r`n") + "`r`n"
        $utf8Bom = [System.Text.UTF8Encoding]::new($true)
        $resolved = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
        [System.IO.File]::WriteAllText($resolved, $text, $utf8Bom)
    }
    catch {
        Write-Error "Could not write $OutputPath - $($_.Exception.Message)"
        return
    }

    $elapsed = (Get-Date) - $script:startedAt
    Write-Host ("Wrote {0} folder rows to {1} in {2:n1}s" -f $script:results.Count, $OutputPath, $elapsed.TotalSeconds)

    if ($script:errored.Count -gt 0) {
        Write-Warning ("Skipped {0} folder(s) due to errors. Re-run with -Verbose to see each one." -f $script:errored.Count)
    }
}
