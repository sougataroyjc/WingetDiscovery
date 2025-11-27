# WingetSearch.psm1 - Intelligent Winget search with multiple strategies

function Write-SearchLog {
    param ([string]$Message)
    $logDir = Join-Path $PSScriptRoot "..\..\Logs"
    if (-not (Test-Path $logDir)) {
        New-Item -Path $logDir -ItemType Directory | Out-Null
    }
    $logFile = Join-Path $logDir "WingetSearch.log"
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    "$timestamp - $Message" | Out-File -FilePath $logFile -Append -Encoding utf8
}

function Search-WingetIntelligent {
    param(
        [Parameter(Mandatory=$true)]
        [string]$ApplicationName,
        
        [hashtable]$Cache = @{},
        [hashtable]$KnownApps = @{}
    )
    
    Write-SearchLog "Starting intelligent search for: $ApplicationName"
    
    if ($Cache.ContainsKey($ApplicationName)) {
        Write-SearchLog "Cache hit for: $ApplicationName"
        return $Cache[$ApplicationName]
    }
    
    $result = [PSCustomObject]@{
        WingetID = ""
        MatchedName = ""
        Version = ""
        Status = "Not Found"
        Confidence = "N/A"
        SearchStrategy = "None"
    }
    
    # Check known applications database first
    $cleanAppName = $ApplicationName -replace '\d+\.\d+[\d\.]*', ''
    $cleanAppName = $cleanAppName -replace '\(.*?\)', ''
    $cleanAppName = $cleanAppName.Trim().ToLower()
    
    if ($KnownApps.ContainsKey($cleanAppName)) {
        $wingetID = $KnownApps[$cleanAppName]
        Write-SearchLog "Found in known apps database: $wingetID"
        
        try {
            $detailOutput = winget show --id $wingetID --exact 2>&1 | Out-String
            $latestVersion = "Unknown"
            $packageName = $ApplicationName
            
            if ($detailOutput -match "Version:\s+(.+)") {
                $latestVersion = $matches[1].Trim()
            }
            if ($detailOutput -match "Name:\s+(.+)") {
                $packageName = $matches[1].Trim()
            }
            
            $result.WingetID = $wingetID
            $result.MatchedName = $packageName
            $result.Version = $latestVersion
            $result.Status = "Found"
            $result.Confidence = "High"
            $result.SearchStrategy = "Known Database"
            
            $Cache[$ApplicationName] = $result
            return $result
        } catch {
            Write-SearchLog "Error verifying known app: $_"
        }
    }
    
    # Try exact match with --exact flag
    $strategies = @(
        @{ Name = "Exact Match"; Query = $ApplicationName; UseExact = $true }
        @{ Name = "Without Version"; Query = ($ApplicationName -replace '\d+\.\d+[\d\.]*', '').Trim(); UseExact = $true }
        @{ Name = "Without Parentheses"; Query = ($ApplicationName -replace '\([^)]*\)', '').Trim(); UseExact = $true }
        @{ Name = "Hyphen to Space"; Query = ($ApplicationName -replace '-', ' '); UseExact = $true }
        @{ Name = "First Two Words"; Query = (($ApplicationName -split '\s+')[0..1] -join ' '); UseExact = $false }
        @{ Name = "First Word"; Query = ($ApplicationName -split '\s+')[0]; UseExact = $false }
    )
    
    foreach ($strategy in $strategies) {
        $query = $strategy.Query
        
        if ([string]::IsNullOrWhiteSpace($query) -or $query.Length -lt 2) {
            continue
        }
        
        Write-SearchLog "Trying strategy: $($strategy.Name) with query: $query"
        $searchResult = Invoke-WingetSearch -Query $query -UseExact $strategy.UseExact
        
        if ($searchResult.Found) {
            $confidence = switch ($strategy.Name) {
                "Exact Match" { "High" }
                "Without Version" { "High" }
                "Without Parentheses" { "High" }
                "Hyphen to Space" { "High" }
                "First Two Words" { "Medium" }
                "First Word" { "Low" }
                default { "Low" }
            }
            
            $result.WingetID = $searchResult.WingetID
            $result.MatchedName = $searchResult.MatchedName
            $result.Version = $searchResult.Version
            $result.Status = "Found"
            $result.Confidence = $confidence
            $result.SearchStrategy = $strategy.Name
            
            $Cache[$ApplicationName] = $result
            
            Write-SearchLog "Found via $($strategy.Name): $($result.WingetID)"
            return $result
        }
    }
    
    Write-SearchLog "No package found for: $ApplicationName"
    $Cache[$ApplicationName] = $result
    return $result
}

function Invoke-WingetSearch {
    param(
        [string]$Query,
        [bool]$UseExact = $true
    )
    
    try {
        $exactFlag = if ($UseExact) { "--exact" } else { "" }
        $output = winget search $Query $exactFlag --accept-source-agreements 2>&1 | Out-String
        
        $lines = $output -split "`n"
        $foundHeader = $false
        
        foreach ($line in $lines) {
            if ($line -match "^Name\s+Id\s+Version") {
                $foundHeader = $true
                continue
            }
            
            if ($foundHeader -and $line.Trim() -ne "" -and $line -notmatch "^-+") {
                if ($line -match "^(.+?)\s{2,}([\w\.-]+\.\w+[\w\.-]*)\s+(.+)$") {
                    return @{
                        Found = $true
                        WingetID = $matches[2].Trim()
                        MatchedName = $matches[1].Trim()
                        Version = $matches[3].Trim()
                    }
                }
            }
        }
        
        return @{ Found = $false }
    }
    catch {
        Write-SearchLog "Error in winget search: $_"
        return @{ Found = $false }
    }
}

function Search-WingetFuzzy {
    param([string]$ApplicationName)
    
    try {
        # Try a broader search without --exact
        $output = winget search $ApplicationName --accept-source-agreements 2>&1 | Out-String
        
        # Parse and get the first result
        $lines = $output -split "`n"
        $foundHeader = $false
        
        foreach ($line in $lines) {
            if ($line -match "^Name\s+Id\s+Version") {
                $foundHeader = $true
                continue
            }
            
            if ($foundHeader -and $line.Trim() -ne "" -and $line -notmatch "^-+") {
                # Parse the line
                if ($line -match "^(.+?)\s{2,}([\w\.-]+\.\w+[\w\.-]*)\s+(.+)$") {
                    $matchedName = $matches[1].Trim()
                    
                    # Calculate similarity score
                    $similarity = Get-StringSimilarity -String1 $ApplicationName.ToLower() -String2 $matchedName.ToLower()
                    
                    # Only return if similarity is above threshold (50%)
                    if ($similarity -ge 50) {
                        return @{
                            Found = $true
                            WingetID = $matches[2].Trim()
                            MatchedName = $matchedName
                            Version = $matches[3].Trim()
                        }
                    }
                }
            }
        }
        
        return @{ Found = $false }
    }
    catch {
        Write-SearchLog "Error in fuzzy search: $_"
        return @{ Found = $false }
    }
}

function Get-CommonVariations {
    param([string]$ApplicationName)
    
    $variations = @()
    
    # Remove common suffixes
    $suffixes = @(
        " \(x64\)", " \(x86\)", " \(64-bit\)", " \(32-bit\)",
        " x64", " x86", " 64-bit", " 32-bit",
        " Desktop", " Professional", " Enterprise", " Standard",
        " Free", " Trial", " Lite"
    )
    
    foreach ($suffix in $suffixes) {
        if ($ApplicationName -match [regex]::Escape($suffix)) {
            $variations += $ApplicationName -replace [regex]::Escape($suffix), ''
        }
    }
    
    # Try with publisher name (common patterns)
    if ($ApplicationName -match "^(Microsoft|Adobe|Google|Oracle|Mozilla|Apple|Autodesk)\s+(.+)") {
        $variations += $matches[2]  # Without publisher
        $variations += "$($matches[1]).$($matches[2])"  # With dot separator
    }
    
    # Try reversing order for Publisher Product format
    if ($ApplicationName -match "^(\w+)\s+(\w+)$") {
        $variations += "$($matches[2]) $($matches[1])"
    }
    
    # Try with hyphens instead of spaces
    $variations += $ApplicationName -replace '\s+', '-'
    
    # Remove version numbers
    $variations += $ApplicationName -replace '\d+\.\d+.*', ''
    
    # Remove everything after first digit
    if ($ApplicationName -match '^([^\d]+)') {
        $variations += $matches[1].Trim()
    }
    
    return $variations | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Select-Object -Unique
}

function Get-StringSimilarity {
    param(
        [string]$String1,
        [string]$String2
    )
    
    if ($String1 -eq $String2) {
        return 100
    }
    
    # Levenshtein distance calculation - simple implementation
    $len1 = $String1.Length
    $len2 = $String2.Length
    
    if ($len1 -eq 0) { return 0 }
    if ($len2 -eq 0) { return 0 }
    
    # Create array using alternative syntax
    $d = @{}
    
    for ($i = 0; $i -le $len1; $i++) {
        $d["$i,0"] = $i
    }
    
    for ($j = 0; $j -le $len2; $j++) {
        $d["0,$j"] = $j
    }
    
    for ($i = 1; $i -le $len1; $i++) {
        for ($j = 1; $j -le $len2; $j++) {
            $cost = if ($String1[$i - 1] -eq $String2[$j - 1]) { 0 } else { 1 }
            
            $deletion = $d["$($i-1),$j"] + 1
            $insertion = $d["$i,$($j-1)"] + 1
            $substitution = $d["$($i-1),$($j-1)"] + $cost
            
            $d["$i,$j"] = [Math]::Min([Math]::Min($deletion, $insertion), $substitution)
        }
    }
    
    $distance = $d["$len1,$len2"]
    $maxLen = [Math]::Max($len1, $len2)
    
    $similarity = [Math]::Round(((1 - ($distance / $maxLen)) * 100), 2)
    
    return $similarity
}

Export-ModuleMember -Function Search-WingetIntelligent, Invoke-WingetSearch, Search-WingetFuzzy, Get-CommonVariations, Get-StringSimilarity, Write-SearchLog
