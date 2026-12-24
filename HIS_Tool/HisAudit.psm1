Set-StrictMode -Version Latest

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$script:HisApiPath = Join-Path $PSScriptRoot "HisApi.psm1"
if (-not (Get-Module -Name "HisApi")) {
    Import-Module $script:HisApiPath -Force
} else {
    # Ensure newly exported helpers exist even if an older HisApi was already loaded
    $hasInvokeGet = $null -ne (Get-Command -Name "Invoke-InventecGet" -Module "HisApi" -ErrorAction SilentlyContinue)
    if (-not $hasInvokeGet) {
        Import-Module $script:HisApiPath -Force
    }
}

function Get-AuditRules {
    [CmdletBinding()]
    param(
        [string]$RulesPath = (Join-Path $PSScriptRoot "audit_rules.json")
    )
    if (-not (Test-Path -LiteralPath $RulesPath)) {
        throw "Không tìm thấy file danh mục rà soát: $RulesPath"
    }
    $raw = Get-Content -LiteralPath $RulesPath -Raw -Encoding UTF8
    $parsed = $raw | ConvertFrom-Json
    $result = New-Object System.Collections.Generic.List[object]
    foreach ($item in @($parsed)) {
        $id = [string](Get-SafeProp $item "Id")
        $grp = [string](Get-SafeProp $item "Group")
        $name = [string](Get-SafeProp $item "Name")
        $kwsRaw = Get-SafeProp $item "Keywords"
        $kws = @(if ($kwsRaw) {
            @($kwsRaw) | ForEach-Object { ([string]$_).Trim() } | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
        })
        if ([string]::IsNullOrWhiteSpace($name)) { continue }
        [void]$result.Add([PSCustomObject]@{
            Id       = $id
            Group    = $grp
            Name     = $name
            Keywords = $kws
        })
    }
    return $result.ToArray()
}

function Format-PatientCode {
    [CmdletBinding()]
    param([AllowEmptyString()][string]$Code)
    if ([string]::IsNullOrWhiteSpace($Code)) { return "" }
    $clean = $Code.Trim()
    if ($clean -match '^\d+$' -and $clean.Length -lt 10) {
        return $clean.PadLeft(10, '0')
    }
    return $clean
}

function Split-BulkCodes {
    [CmdletBinding()]
    param([AllowEmptyString()][string]$RawText)
    if ([string]::IsNullOrWhiteSpace($RawText)) { return @() }
    $parts = $RawText -split '[\r\n,;\t\s]+'
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($p in $parts) {
        $clean = $p.Trim()
        if ([string]::IsNullOrWhiteSpace($clean)) { continue }
        if ($seen.Add($clean)) {
            [void]$list.Add($clean)
        }
    }
    return $list.ToArray()
}

function Format-SignerDisplay {
    [CmdletBinding()]
    param([AllowEmptyString()][string]$RawSigners)
    if ([string]::IsNullOrWhiteSpace($RawSigners)) { return "" }
    $parts = $RawSigners -split '[,;]+'
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($p in $parts) {
        $s = $p.Trim()
        if ([string]::IsNullOrWhiteSpace($s)) { continue }
        if ($s -match '^#@!@#\d+$') {
            [void]$out.Add("[Bệnh nhân]")
        } else {
            [void]$out.Add($s)
        }
    }
    return ($out -join ", ")
}

function Test-IsUserInSignerList {
    [CmdletBinding()]
    param(
        [AllowEmptyString()][string]$RawSigners,
        [AllowEmptyString()][string]$LoginName
    )
    if ([string]::IsNullOrWhiteSpace($RawSigners) -or [string]::IsNullOrWhiteSpace($LoginName)) { return $false }
    $target = $LoginName.Trim().ToLowerInvariant()
    $parts = $RawSigners -split '[,;]+'
    foreach ($p in $parts) {
        $s = $p.Trim().ToLowerInvariant()
        if ($s -eq $target) { return $true }
    }
    return $false
}

function Format-TreatmentIcd {
    param($RowObj)
    $code = ([string](Get-SafeProp $RowObj "ICD_CODE")).Trim()
    $name = ([string](Get-SafeProp $RowObj "ICD_NAME")).Trim()
    $main = (@($code, $name) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join " - "
    $subCode = (([string](Get-SafeProp $RowObj "ICD_SUB_CODE")).Trim() -replace '^;+', '').Trim()
    $subText = (([string](Get-SafeProp $RowObj "ICD_TEXT")).Trim() -replace '^;+', '').Trim()
    if (-not [string]::IsNullOrWhiteSpace($subCode) -or -not [string]::IsNullOrWhiteSpace($subText)) {
        $sub = (@($subCode, $subText) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join " - "
        if ($main) { return "$main | Kèm: $sub" }
        return $sub
    }
    return $main
}

function ConvertTo-AuditTreatmentObject {
    param($RawTreatment, [string]$InputCode)
    $inTimeRaw = Get-SafeProp $RawTreatment "IN_TIME"
    $outTimeRaw = Get-SafeProp $RawTreatment "OUT_TIME"
    $deptEnd = [string](Get-SafeProp $RawTreatment "END_DEPARTMENT_NAME")
    $deptLast = [string](Get-SafeProp $RawTreatment "LAST_DEPARTMENT_NAME")
    $khoa = if (-not [string]::IsNullOrWhiteSpace($deptEnd)) { $deptEnd.Trim() } else { $deptLast.Trim() }

    return [PSCustomObject]@{
        TreatmentId   = [string](Get-SafeProp $RawTreatment "ID")
        TreatmentCode = [string](Get-SafeProp $RawTreatment "TREATMENT_CODE")
        PatientCode   = [string](Get-SafeProp $RawTreatment "TDL_PATIENT_CODE")
        HoTen         = ([string](Get-SafeProp $RawTreatment "TDL_PATIENT_NAME")).Trim()
        InTimeRaw     = if ($inTimeRaw) { [long]$inTimeRaw } else { [long]0 }
        VaoVien       = Format-HisTime -TimeValue $inTimeRaw -Mode "DateTime"
        RaVien        = Format-HisTime -TimeValue $outTimeRaw -Mode "DateTime"
        Khoa          = $khoa
        ChanDoan      = Format-TreatmentIcd -RowObj $RawTreatment
        InputCode     = $InputCode
    }
}

function Resolve-AuditTreatments {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Session,
        [Parameter(Mandatory = $true)][string]$Code,
        [ValidateSet("Auto", "Treatment", "Patient")]
        [string]$Mode = "Auto"
    )
    $clean = $Code.Trim()
    if ([string]::IsNullOrWhiteSpace($clean)) { return @() }
    $mosUri = [string]$Session.Config.MosBaseUri
    $rows = @()

    if ($Mode -eq "Patient") {
        $pCode = Format-PatientCode -Code $clean
        $resp = Invoke-InventecGet -Session $Session -BaseUri $mosUri -UriPath "api/HisTreatment/GetView" -Filter @{
            PATIENT_CODE__EXACT = $pCode
        } -Limit 200
        if ($resp -and $resp.Success -and $resp.Data) {
            $rows = @($resp.Data)
        }
    } elseif ($Mode -eq "Treatment") {
        $tCode = Format-TreatmentCode -Code $clean
        $resp = Invoke-InventecGet -Session $Session -BaseUri $mosUri -UriPath "api/HisTreatment/GetView" -Filter @{
            TREATMENT_CODE__EXACT = $tCode
        } -Limit 5
        if ($resp -and $resp.Success -and $resp.Data) {
            $rows = @($resp.Data)
        }
    } else {
        # Auto mode
        $isDigits = ($clean -match '^\d+$')
        if ($isDigits -and $clean.Length -eq 10) {
            $pResp = Invoke-InventecGet -Session $Session -BaseUri $mosUri -UriPath "api/HisTreatment/GetView" -Filter @{
                PATIENT_CODE__EXACT = $clean
            } -Limit 200
            if ($pResp -and $pResp.Success -and $pResp.Data -and @($pResp.Data).Count -gt 0) {
                $rows = @($pResp.Data)
            } else {
                $tCode = Format-TreatmentCode -Code $clean
                $tResp = Invoke-InventecGet -Session $Session -BaseUri $mosUri -UriPath "api/HisTreatment/GetView" -Filter @{
                    TREATMENT_CODE__EXACT = $tCode
                } -Limit 5
                if ($tResp -and $tResp.Success -and $tResp.Data) {
                    $rows = @($tResp.Data)
                }
            }
        } elseif ($isDigits -and ($clean.Length -eq 11 -or $clean.Length -eq 12)) {
            $tCode = Format-TreatmentCode -Code $clean
            $tResp = Invoke-InventecGet -Session $Session -BaseUri $mosUri -UriPath "api/HisTreatment/GetView" -Filter @{
                TREATMENT_CODE__EXACT = $tCode
            } -Limit 5
            if ($tResp -and $tResp.Success -and $tResp.Data) {
                $rows = @($tResp.Data)
            }
        } else {
            $tCode = Format-TreatmentCode -Code $clean
            $tResp = Invoke-InventecGet -Session $Session -BaseUri $mosUri -UriPath "api/HisTreatment/GetView" -Filter @{
                TREATMENT_CODE__EXACT = $tCode
            } -Limit 5
            if ($tResp -and $tResp.Success -and $tResp.Data -and @($tResp.Data).Count -gt 0) {
                $rows = @($tResp.Data)
            } elseif ($isDigits -and $clean.Length -lt 10) {
                $pCode = Format-PatientCode -Code $clean
                $pResp = Invoke-InventecGet -Session $Session -BaseUri $mosUri -UriPath "api/HisTreatment/GetView" -Filter @{
                    PATIENT_CODE__EXACT = $pCode
                } -Limit 200
                if ($pResp -and $pResp.Success -and $pResp.Data) {
                    $rows = @($pResp.Data)
                }
            }
        }
    }

    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($r in $rows) {
        $tc = [string](Get-SafeProp $r "TREATMENT_CODE")
        if ([string]::IsNullOrWhiteSpace($tc) -or -not $seen.Add($tc)) { continue }
        [void]$list.Add((ConvertTo-AuditTreatmentObject -RawTreatment $r -InputCode $clean))
    }

    return @($list | Sort-Object -Property InTimeRaw -Descending)
}

function Get-MatchedRuleName {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Document,
        [AllowEmptyCollection()][object[]]$Rules = @()
    )
    if (-not $Rules -or $Rules.Count -eq 0) { return "" }

    $normName = ConvertTo-NormalizedText -Text ([string](Get-SafeProp $Document "DOCUMENT_NAME"))
    $normType = ConvertTo-NormalizedText -Text ([string](Get-SafeProp $Document "DOCUMENT_TYPE_NAME"))
    $normGroup = ConvertTo-NormalizedText -Text ([string](Get-SafeProp $Document "DOCUMENT_GROUP_NAME"))
    $combined = (@($normName, $normType, $normGroup) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join " | "
    if ([string]::IsNullOrWhiteSpace($combined)) { return "" }

    $bestRuleName = ""
    $bestKwLen = -1
    $bestInName = $false

    foreach ($rule in $Rules) {
        $rName = [string](Get-SafeProp $rule "Name")
        $kws = @(if (Get-SafeProp $rule "Keywords") { Get-SafeProp $rule "Keywords" })
        foreach ($kw in $kws) {
            $nkw = ConvertTo-NormalizedText -Text ([string]$kw)
            if ([string]::IsNullOrWhiteSpace($nkw)) { continue }
            $inName = ($normName.Contains($nkw) -or $normType.Contains($nkw))
            $inAny = ($inName -or $normGroup.Contains($nkw))
            if (-not $inAny) { continue }

            $kwLen = $nkw.Length
            $isBetter = $false
            if ($kwLen -gt $bestKwLen) {
                $isBetter = $true
            } elseif ($kwLen -eq $bestKwLen -and $inName -and -not $bestInName) {
                $isBetter = $true
            }
            if ($isBetter) {
                $bestKwLen = $kwLen
                $bestRuleName = $rName
                $bestInName = $inName
            }
        }
    }
    return $bestRuleName
}

function Get-AllEmrDocuments {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Session,
        [Parameter(Mandatory = $true)][string]$TreatmentCode,
        [int]$PageSize = 200
    )
    $emrUri = [string]$Session.Config.EmrBaseUri
    $all = New-Object System.Collections.Generic.List[object]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $start = 0

    while ($true) {
        $resp = Invoke-InventecGet -Session $Session -BaseUri $emrUri -UriPath "api/EmrDocument/GetView" -Filter @{
            TREATMENT_CODE__EXACT = $TreatmentCode
            IS_DELETE             = $false
        } -Start $start -Limit $PageSize
        $batch = @(if ($resp -and $resp.Success -and $resp.Data) { $resp.Data })
        if ($batch.Count -eq 0) { break }
        $added = 0
        foreach ($d in $batch) {
            $id = [string](Get-SafeProp $d "ID")
            if (-not [string]::IsNullOrWhiteSpace($id) -and $seen.Add($id)) {
                [void]$all.Add($d)
                $added++
            }
        }
        if ($batch.Count -lt $PageSize -or $added -eq 0) { break }
        $start += $PageSize
    }
    return @($all | Sort-Object CREATE_TIME)
}

function Get-EmrDocumentDayKey {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Document,
        [switch]$PreferNameDate
    )
    $createRaw = ([string](Get-SafeProp $Document "CREATE_TIME")).Trim()
    $createYear = 0
    $createMonth = 0
    if ($createRaw.Length -ge 6) {
        [void][int]::TryParse($createRaw.Substring(0, 4), [ref]$createYear)
        [void][int]::TryParse($createRaw.Substring(4, 2), [ref]$createMonth)
    }

    if ($PreferNameDate) {
        $docName = ([string](Get-SafeProp $Document "DOCUMENT_NAME")).Trim()
        if (-not [string]::IsNullOrWhiteSpace($docName)) {
            $m = [regex]::Match($docName, '(?<!\d)(\d{1,2})[/\.\-](\d{1,2})(?:[/\.\-](\d{2,4}))?(?!\d)')
            if ($m.Success) {
                $day = [int]$m.Groups[1].Value
                $mon = [int]$m.Groups[2].Value
                $yr = 0
                if ($m.Groups[3].Success -and -not [string]::IsNullOrWhiteSpace($m.Groups[3].Value)) {
                    $yrStr = $m.Groups[3].Value
                    $yr = [int]$yrStr
                    if ($yrStr.Length -eq 2) { $yr += 2000 }
                } elseif ($createYear -gt 0) {
                    $yr = $createYear
                    if ($createMonth -eq 1 -and $mon -eq 12) {
                        $yr = $createYear - 1
                    }
                }
                if ($yr -ge 2000 -and $mon -ge 1 -and $mon -le 12 -and $day -ge 1 -and $day -le 31) {
                    $candidate = "{0:D4}{1:D2}{2:D2}" -f $yr, $mon, $day
                    $parsedDt = [datetime]::MinValue
                    if ([datetime]::TryParseExact($candidate, "yyyyMMdd", [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$parsedDt)) {
                        return $candidate
                    }
                }
            }
        }
    }

    foreach ($fieldName in @("DOCUMENT_DATE", "DOCUMENT_TIME", "CREATE_TIME")) {
        $val = ([string](Get-SafeProp $Document $fieldName)).Trim()
        if ($val.Length -ge 8 -and $val -ne "0") {
            $dk = $val.Substring(0, 8)
            $parsedDt = [datetime]::MinValue
            if ([datetime]::TryParseExact($dk, "yyyyMMdd", [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$parsedDt)) {
                return $dk
            }
        }
    }
    return ""
}

function Test-DayMatchInSet {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$TargetDayKey,
        [AllowEmptyCollection()][string[]]$CandidateDayKeys = @(),
        [int]$ToleranceDays = 0
    )
    if ([string]::IsNullOrWhiteSpace($TargetDayKey) -or -not $CandidateDayKeys -or $CandidateDayKeys.Count -eq 0) {
        return $false
    }
    $targetDt = [datetime]::MinValue
    if (-not [datetime]::TryParseExact($TargetDayKey, "yyyyMMdd", [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$targetDt)) {
        return $false
    }
    if ($ToleranceDays -le 0) {
        return ($CandidateDayKeys -contains $TargetDayKey)
    }
    foreach ($ck in $CandidateDayKeys) {
        if ([string]::IsNullOrWhiteSpace($ck)) { continue }
        $candDt = [datetime]::MinValue
        if ([datetime]::TryParseExact($ck, "yyyyMMdd", [System.Globalization.CultureInfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$candDt)) {
            if ([Math]::Abs(($candDt - $targetDt).Days) -le $ToleranceDays) {
                return $true
            }
        }
    }
    return $false
}

function Format-DayKeyDisplay {
    param([string]$DayKey)
    if ($DayKey -and $DayKey.Length -eq 8) {
        return "$($DayKey.Substring(6, 2))/$($DayKey.Substring(4, 2))/$($DayKey.Substring(0, 4))"
    }
    return $DayKey
}

function Get-MosSereServByType {
    param(
        $Session,
        [long]$TreatmentId,
        [int]$ServiceTypeId,
        [int]$PageSize = 1000
    )
    $mosUri = [string]$Session.Config.MosBaseUri
    $all = New-Object System.Collections.Generic.List[object]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $start = 0

    while ($true) {
        $resp = Invoke-InventecGet -Session $Session -BaseUri $mosUri -UriPath "api/HisSereServ/Get" -Filter @{
            TREATMENT_IDs       = @($TreatmentId)
            TDL_SERVICE_TYPE_ID = $ServiceTypeId
        } -Start $start -Limit $PageSize
        $batch = @(if ($resp -and $resp.Success -and $resp.Data) { $resp.Data })
        if ($batch.Count -eq 0) { break }
        $added = 0
        foreach ($ss in $batch) {
            $id = [string](Get-SafeProp $ss "ID")
            if (-not [string]::IsNullOrWhiteSpace($id) -and $seen.Add($id)) {
                $isNoExec = Get-SafeProp $ss "IS_NO_EXECUTE"
                if ($null -eq $isNoExec -or [int]$isNoExec -eq 0) {
                    [void]$all.Add($ss)
                }
                $added++
            }
        }
        if ($batch.Count -lt $PageSize -or $added -eq 0) { break }
        $start += $PageSize
    }
    return $all.ToArray()
}

function Invoke-TreatmentCrossCheckAudit {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Session,
        [Parameter(Mandatory = $true)]$Treatment,
        [AllowEmptyCollection()][object[]]$ActiveEmrDocs = @(),
        [switch]$CheckClvtMri,
        [switch]$CheckDrugDisclosure,
        [switch]$CheckCareSheet,
        [switch]$CheckVitalSigns,
        [switch]$CheckBloodConsult,
        [switch]$CheckSurgeryConsult
    )
    $findings = New-Object System.Collections.Generic.List[object]
    if (-not ($CheckClvtMri -or $CheckDrugDisclosure -or $CheckCareSheet -or $CheckVitalSigns -or $CheckBloodConsult -or $CheckSurgeryConsult)) {
        return @()
    }

    $treatId = [long]$Treatment.TreatmentId

    # Build EMR day sets
    $consultSet = New-Object 'System.Collections.Generic.HashSet[string]'
    $drugDiscSet = New-Object 'System.Collections.Generic.HashSet[string]'
    $careSet = New-Object 'System.Collections.Generic.HashSet[string]'
    $vitalSignsSet = New-Object 'System.Collections.Generic.HashSet[string]'
    $treatSheetCounts = @{}

    foreach ($doc in @($ActiveEmrDocs)) {
        $dn = ConvertTo-NormalizedText -Text ([string](Get-SafeProp $doc "DOCUMENT_NAME"))
        $dt = ConvertTo-NormalizedText -Text ([string](Get-SafeProp $doc "DOCUMENT_TYPE_NAME"))
        $combined = "$dn | $dt"

        if ($combined.Contains("hoi chan")) {
            $dk = Get-EmrDocumentDayKey -Document $doc
            if ($dk) { [void]$consultSet.Add($dk) }
        }
        if ($combined.Contains("cong khai")) {
            $dk = Get-EmrDocumentDayKey -Document $doc -PreferNameDate
            if ($dk) { [void]$drugDiscSet.Add($dk) }
        }
        if ($combined.Contains("cham soc")) {
            $dk = Get-EmrDocumentDayKey -Document $doc
            if ($dk) { [void]$careSet.Add($dk) }
        }
        if ($combined.Contains("chuc nang song") -or $combined.Contains("dau hieu sinh ton")) {
            $dk = Get-EmrDocumentDayKey -Document $doc
            if ($dk) { [void]$vitalSignsSet.Add($dk) }
        }
        if ($dt.Contains("to dieu tri") -or ($dn.Contains("to dieu tri") -and -not $dn.Contains("so ket"))) {
            $dk = Get-EmrDocumentDayKey -Document $doc
            if ($dk) {
                if ($treatSheetCounts.ContainsKey($dk)) { $treatSheetCounts[$dk]++ }
                else { $treatSheetCounts[$dk] = 1 }
            }
        }
    }

    $consultDays = @($consultSet)
    $drugDiscDays = @($drugDiscSet)
    $careDays = @($careSet)
    $vitalSignsDays = @($vitalSignsSet)

    $addFinding = {
        param([string]$DayKey, [string]$Loai, [string]$QuyTac, [string]$CanCu, [string]$KetQua)
        [void]$findings.Add([PSCustomObject]@{
            TreatmentCode = $Treatment.TreatmentCode
            PatientCode   = $Treatment.PatientCode
            HoTen         = $Treatment.HoTen
            NgayPhatSinh  = Format-DayKeyDisplay -DayKey $DayKey
            DayKey        = $DayKey
            LoaiKiemTra   = $Loai
            QuyTac        = $QuyTac
            CanCu         = $CanCu
            KetQua        = $KetQua
        })
    }

    # 1. CLVT / MRI -> Biên bản hội chẩn (cùng ngày)
    if ($CheckClvtMri) {
        $haList = @(Get-MosSereServByType -Session $Session -TreatmentId $treatId -ServiceTypeId 3)
        $byDay = @{}
        foreach ($ss in $haList) {
            $sName = ([string](Get-SafeProp $ss "TDL_SERVICE_NAME")).Trim()
            $normS = ConvertTo-NormalizedText -Text $sName
            if ($normS -notmatch '(cat lop vi tinh|clvt|cvlt|\bct\b|cong huong tu|\bmri\b)') { continue }
            $tStr = ([string](Get-SafeProp $ss "TDL_INTRUCTION_TIME")).Trim()
            if ($tStr.Length -lt 8) { continue }
            $dk = $tStr.Substring(0, 8)
            if (-not $byDay.ContainsKey($dk)) {
                $byDay[$dk] = New-Object System.Collections.Generic.List[string]
            }
            if (-not $byDay[$dk].Contains($sName)) { [void]$byDay[$dk].Add($sName) }
        }
        foreach ($dk in ($byDay.Keys | Sort-Object)) {
            if (-not (Test-DayMatchInSet -TargetDayKey $dk -CandidateDayKeys $consultDays -ToleranceDays 0)) {
                & $addFinding $dk "CLVT / MRI" "Cùng ngày (0)" ($byDay[$dk] -join "; ") "Thiếu biên bản hội chẩn chụp CLVT/MRI"
            }
        }
    }

    # 2. Y lệnh thuốc -> Phiếu công khai thuốc (theo đợt điều trị — ký 1 lần lúc ra viện)
    if ($CheckDrugDisclosure) {
        $drugList = @(Get-MosSereServByType -Session $Session -TreatmentId $treatId -ServiceTypeId 6)
        if ($drugList.Count -gt 0 -and $drugDiscDays.Count -eq 0) {
            $drugDaySet = New-Object 'System.Collections.Generic.HashSet[string]'
            $lastDrugDay = ""
            foreach ($ss in $drugList) {
                $tStr = ([string](Get-SafeProp $ss "TDL_INTRUCTION_TIME")).Trim()
                if ($tStr.Length -ge 8) {
                    $dk = $tStr.Substring(0, 8)
                    [void]$drugDaySet.Add($dk)
                    if ($dk -gt $lastDrugDay) { $lastDrugDay = $dk }
                }
            }
            $displayDayKey = $lastDrugDay
            $outRaw = ([string](Get-SafeProp $Treatment "RaVien")).Trim()
            if ($outRaw -match '^(\d{2})/(\d{2})/(\d{4})') {
                $displayDayKey = "$($Matches[3])$($Matches[2])$($Matches[1])"
            }
            $dayCount = $drugDaySet.Count
            & $addFinding $displayDayKey "Công khai thuốc" "Theo đợt (ra viện)" "Có $($drugList.Count) y lệnh thuốc ($dayCount ngày)" "Thiếu phiếu công khai thuốc"
        }
    }

    # 3. Tờ điều trị -> Phiếu chăm sóc (cùng ngày)
    if ($CheckCareSheet) {
        foreach ($dk in ($treatSheetCounts.Keys | Sort-Object)) {
            if (-not (Test-DayMatchInSet -TargetDayKey $dk -CandidateDayKeys $careDays -ToleranceDays 0)) {
                & $addFinding $dk "Phiếu chăm sóc" "Cùng ngày (0)" "Có $($treatSheetCounts[$dk]) tờ điều trị" "Thiếu phiếu chăm sóc"
            }
        }
    }

    # 6. Tờ điều trị -> Phiếu theo dõi chức năng sống (cùng ngày)
    if ($CheckVitalSigns) {
        foreach ($dk in ($treatSheetCounts.Keys | Sort-Object)) {
            if (-not (Test-DayMatchInSet -TargetDayKey $dk -CandidateDayKeys $vitalSignsDays -ToleranceDays 0)) {
                & $addFinding $dk "Chức năng sống" "Cùng ngày (0)" "Có $($treatSheetCounts[$dk]) tờ điều trị" "Thiếu phiếu theo dõi chức năng sống"
            }
        }
    }

    # 4. Chỉ định truyền máu -> Biên bản hội chẩn (±1 ngày)
    if ($CheckBloodConsult) {
        $bloodList = @(Get-MosSereServByType -Session $Session -TreatmentId $treatId -ServiceTypeId 14)
        $byDay = @{}
        foreach ($ss in $bloodList) {
            $sName = ([string](Get-SafeProp $ss "TDL_SERVICE_NAME")).Trim()
            $normS = ConvertTo-NormalizedText -Text $sName
            if ($normS -match 'phi van chuyen|van chuyen') { continue }
            $tStr = ([string](Get-SafeProp $ss "TDL_INTRUCTION_TIME")).Trim()
            if ($tStr.Length -lt 8) { continue }
            $dk = $tStr.Substring(0, 8)
            if (-not $byDay.ContainsKey($dk)) {
                $byDay[$dk] = New-Object System.Collections.Generic.List[string]
            }
            if (-not $byDay[$dk].Contains($sName)) { [void]$byDay[$dk].Add($sName) }
        }
        foreach ($dk in ($byDay.Keys | Sort-Object)) {
            if (-not (Test-DayMatchInSet -TargetDayKey $dk -CandidateDayKeys $consultDays -ToleranceDays 1)) {
                & $addFinding $dk "Truyền máu" "±1 ngày" ($byDay[$dk] -join "; ") "Thiếu biên bản hội chẩn truyền máu"
            }
        }
    }

    # 5. Chỉ định phẫu thuật -> Biên bản hội chẩn (±1 ngày)
    if ($CheckSurgeryConsult) {
        $ptList = @(Get-MosSereServByType -Session $Session -TreatmentId $treatId -ServiceTypeId 11)
        $byDay = @{}
        foreach ($ss in $ptList) {
            $sName = ([string](Get-SafeProp $ss "TDL_SERVICE_NAME")).Trim()
            $tStr = ([string](Get-SafeProp $ss "TDL_INTRUCTION_TIME")).Trim()
            if ($tStr.Length -lt 8) { continue }
            $dk = $tStr.Substring(0, 8)
            if (-not $byDay.ContainsKey($dk)) {
                $byDay[$dk] = New-Object System.Collections.Generic.List[string]
            }
            if (-not $byDay[$dk].Contains($sName)) { [void]$byDay[$dk].Add($sName) }
        }
        foreach ($dk in ($byDay.Keys | Sort-Object)) {
            if (-not (Test-DayMatchInSet -TargetDayKey $dk -CandidateDayKeys $consultDays -ToleranceDays 1)) {
                & $addFinding $dk "Phẫu thuật" "±1 ngày" ($byDay[$dk] -join "; ") "Thiếu biên bản hội chẩn phẫu thuật"
            }
        }
    }

    return @($findings | Sort-Object DayKey, LoaiKiemTra)
}

function Invoke-TreatmentSignatureAudit {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Session,
        [Parameter(Mandatory = $true)]$Treatment,
        [AllowEmptyCollection()][object[]]$SelectedRules = @(),
        [switch]$IncludeAllDocs
    )
    $rawDocs = @(Get-AllEmrDocuments -Session $Session -TreatmentCode $Treatment.TreatmentCode)

    $activeDocs = @($rawDocs | Where-Object {
        $cancelLogin = [string](Get-SafeProp $_ "CANCEL_LOGINNAME")
        [string]::IsNullOrWhiteSpace($cancelLogin)
    })

    $myLogin = [string](Get-SafeProp $Session "LoginName")
    $dotParts = @()
    if (-not [string]::IsNullOrWhiteSpace($Treatment.VaoVien)) { $dotParts += $Treatment.VaoVien }
    if (-not [string]::IsNullOrWhiteSpace($Treatment.RaVien)) { $dotParts += $Treatment.RaVien }
    $dotDieuTri = ($dotParts -join " -> ")

    $auditedDocs = New-Object System.Collections.Generic.List[object]
    $matchedCount = 0
    $missingSignCount = 0
    $rejectedOrFailedCount = 0

    foreach ($doc in $activeDocs) {
        $matchedRule = Get-MatchedRuleName -Document $doc -Rules $SelectedRules
        $isMatched = (-not [string]::IsNullOrWhiteSpace($matchedRule))
        if ($isMatched) { $matchedCount++ }

        if (-not $IncludeAllDocs -and -not $isMatched) {
            continue
        }

        $rejecter = ([string](Get-SafeProp $doc "REJECTER")).Trim()
        $rejectTime = Format-HisTime -TimeValue (Get-SafeProp $doc "REJECT_TIME") -Mode "DateTime"
        $rejectReason = ([string](Get-SafeProp $doc "REJECT_REASON")).Trim()
        $resignFailedVal = Get-SafeProp $doc "COUNT_RESIGN_FAILED"
        $resignFailed = if ($null -ne $resignFailedVal) { [int]$resignFailedVal } else { 0 }
        $unSignersRaw = ([string](Get-SafeProp $doc "UN_SIGNERS")).Trim()
        $nextSignerRaw = ([string](Get-SafeProp $doc "NEXT_SIGNER")).Trim()
        $nextRoom = ([string](Get-SafeProp $doc "NEXT_ROOM")).Trim()
        $isParallelVal = Get-SafeProp $doc "IS_SIGN_PARALLEL"
        $isParallel = if ($null -ne $isParallelVal) { [int]$isParallelVal } else { 0 }

        $trangThai = "Đủ chữ ký"
        $severity = 0
        $rejectInfo = ""

        if (-not [string]::IsNullOrWhiteSpace($rejecter)) {
            $trangThai = "Bị từ chối"
            $severity = 3
            $rParts = @("Từ chối bởi: $rejecter")
            if (-not [string]::IsNullOrWhiteSpace($rejectTime)) { $rParts += "($rejectTime)" }
            if (-not [string]::IsNullOrWhiteSpace($rejectReason)) { $rParts += "- $rejectReason" }
            $rejectInfo = ($rParts -join " ")
            $rejectedOrFailedCount++
        } elseif ($resignFailed -gt 0) {
            $trangThai = "Lỗi ký số"
            $severity = 3
            $rejectInfo = "Lỗi ký lại ($resignFailed lần)"
            $rejectedOrFailedCount++
        } elseif (-not [string]::IsNullOrWhiteSpace($unSignersRaw) -or -not [string]::IsNullOrWhiteSpace($nextSignerRaw)) {
            $trangThai = "Thiếu chữ ký"
            $severity = 2
            $missingSignCount++
        }

        $isMyTurn = $false
        if ($severity -gt 0 -and -not [string]::IsNullOrWhiteSpace($myLogin)) {
            if (Test-IsUserInSignerList -RawSigners $nextSignerRaw -LoginName $myLogin) {
                $isMyTurn = $true
            } elseif ($isParallel -eq 1 -and (Test-IsUserInSignerList -RawSigners $unSignersRaw -LoginName $myLogin)) {
                $isMyTurn = $true
            }
        }

        $docIdVal = Get-SafeProp $doc "ID"
        [void]$auditedDocs.Add([PSCustomObject]@{
            DocumentId        = [string]$docIdVal
            DocumentCode      = ([string](Get-SafeProp $doc "DOCUMENT_CODE")).Trim()
            DocumentName      = ([string](Get-SafeProp $doc "DOCUMENT_NAME")).Trim()
            DocumentTypeName  = ([string](Get-SafeProp $doc "DOCUMENT_TYPE_NAME")).Trim()
            LastVersionUrl    = ([string](Get-SafeProp $doc "LAST_VERSION_URL")).Trim()
            TrangThai         = $trangThai
            Severity          = $severity
            IsMyTurn          = $isMyTurn
            MatchedRule       = if ($isMatched) { $matchedRule } else { "(Ngoài danh mục)" }
            TreatmentCode     = $Treatment.TreatmentCode
            PatientCode       = $Treatment.PatientCode
            HoTen             = $Treatment.HoTen
            VaoVien           = $Treatment.VaoVien
            RaVien            = $Treatment.RaVien
            DotDieuTri        = $dotDieuTri
            UnSignersRaw      = $unSignersRaw
            UnSignersDisplay  = Format-SignerDisplay -RawSigners $unSignersRaw
            NextSigner        = Format-SignerDisplay -RawSigners $nextSignerRaw
            NextRoom          = $nextRoom
            RejectInfo        = $rejectInfo
            CreateTime        = Format-HisTime -TimeValue (Get-SafeProp $doc "CREATE_TIME") -Mode "DateTime"
            CountResignFailed = $resignFailed
        })
    }

    $trangThaiHS = if ($rejectedOrFailedCount -gt 0) {
        "Có từ chối / lỗi"
    } elseif ($missingSignCount -gt 0) {
        "Thiếu chữ ký"
    } elseif ($auditedDocs.Count -eq 0) {
        "Không có VB khớp"
    } else {
        "Đủ chữ ký"
    }

    $summary = [PSCustomObject]@{
        TreatmentCode    = $Treatment.TreatmentCode
        PatientCode      = $Treatment.PatientCode
        HoTen            = $Treatment.HoTen
        VaoVien          = $Treatment.VaoVien
        RaVien           = $Treatment.RaVien
        Khoa             = $Treatment.Khoa
        TotalEmrDocs     = $activeDocs.Count
        MatchedDocs      = $matchedCount
        MissingSignCount = $missingSignCount
        RejectedCount    = $rejectedOrFailedCount
        TrangThaiHoSo    = $trangThaiHS
        HasIssue         = (($missingSignCount + $rejectedOrFailedCount) -gt 0)
    }

    return [PSCustomObject]@{
        TreatmentSummary = $summary
        Documents        = $auditedDocs.ToArray()
        AllActiveDocs    = $activeDocs
    }
}

function Get-EmrDocumentPreviewPdf {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Session,
        [Parameter(Mandatory = $true)][string]$DocumentId,
        [AllowEmptyString()][string]$DocumentCode = "",
        [AllowEmptyString()][string]$DocumentName = "",
        [AllowEmptyString()][string]$LastVersionUrl = ""
    )
    $previewDir = Join-Path ([System.IO.Path]::GetTempPath()) "HisAuditPreview"
    if (-not (Test-Path -LiteralPath $previewDir)) {
        New-Item -ItemType Directory -Path $previewDir -Force | Out-Null
    }
    $safeCode = Get-SafeFileName -Name $(if ($DocumentCode) { $DocumentCode } else { $DocumentId }) -MaxLength 24
    $safeName = Get-SafeFileName -Name $(if ($DocumentName) { $DocumentName } else { "EMR" }) -MaxLength 60
    $outPath = Join-Path $previewDir "${safeCode}_${safeName}.pdf"

    $fssUri = [string]$Session.Config.FssBaseUri
    $emrUri = [string]$Session.Config.EmrBaseUri
    $ok = $false

    if (-not [string]::IsNullOrWhiteSpace($LastVersionUrl)) {
        $cleanUrl = $LastVersionUrl.Replace('\', '/').TrimStart('/')
        $fullUrl = if ($cleanUrl -match '^https?://') { $cleanUrl } else { "$($fssUri.TrimEnd('/'))/$cleanUrl" }
        try {
            Invoke-WebRequest -Uri $fullUrl -OutFile $outPath -UseBasicParsing -TimeoutSec 30
            if (Test-PdfFile -Path $outPath) {
                $ok = $true
            } else {
                Remove-Item -LiteralPath $outPath -Force -ErrorAction SilentlyContinue
            }
        } catch {
            Remove-Item -LiteralPath $outPath -Force -ErrorAction SilentlyContinue
        }
    }

    if (-not $ok) {
        $dlResp = Invoke-InventecPost -Session $Session -BaseUri $emrUri -UriPath "api/EmrDocument/DownloadFile" -ApiData @{
            EmrDocumentViewFilter = @{ ID = [long]$DocumentId }
            IsMerge               = $false
            IsView                = $true
        }
        if ($dlResp -and $dlResp.Success -and $dlResp.Data) {
            $item = @($dlResp.Data)[0]
            $b64Data = Get-SafeProp $item "Base64Data"
            if ($b64Data) {
                $bytes = [Convert]::FromBase64String([string]$b64Data)
                [System.IO.File]::WriteAllBytes($outPath, $bytes)
                if (Test-PdfFile -Path $outPath) {
                    $ok = $true
                } else {
                    Remove-Item -LiteralPath $outPath -Force -ErrorAction SilentlyContinue
                }
            }
        }
    }

    if (-not $ok) {
        throw "Không tải được file PDF của văn bản '$DocumentCode' (có thể file mất trên FSS hoặc lỗi quyền truy cập)."
    }
    return $outPath
}

function Invoke-EmrSignDocumentHsm {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Session,
        [Parameter(Mandatory = $true)][string]$DocumentId,
        [bool]$UseElectronicSign = $false
    )
    $loginName = ([string](Get-SafeProp $Session "LoginName")).Trim()
    if ([string]::IsNullOrWhiteSpace($loginName)) {
        throw "Không xác định được tài khoản đăng nhập hiện tại."
    }

    $emrUri = [string]$Session.Config.EmrBaseUri
    $signResp = Invoke-InventecGet -Session $Session -BaseUri $emrUri -UriPath "api/EmrSign/GetView" -Filter @{
        DOCUMENT_ID = [long]$DocumentId
    } -Limit 100

    if (-not $signResp -or -not $signResp.Success -or -not $signResp.Data) {
        throw "Không lấy được danh sách lượt ký (EmrSign) của văn bản."
    }

    $candidates = @($signResp.Data) | Where-Object {
        $sLogin = ([string](Get-SafeProp $_ "LOGINNAME")).Trim()
        $signTime = Get-SafeProp $_ "SIGN_TIME"
        $cancelTime = Get-SafeProp $_ "CANCEL_TIME"
        $rejectTime = Get-SafeProp $_ "REJECT_TIME"
        $noSign = ($null -eq $signTime -or [string]$signTime -eq "" -or [string]$signTime -eq "0")
        $noCancel = ($null -eq $cancelTime -or [string]$cancelTime -eq "" -or [string]$cancelTime -eq "0")
        $noReject = ($null -eq $rejectTime -or [string]$rejectTime -eq "" -or [string]$rejectTime -eq "0")
        ($sLogin.Equals($loginName, [System.StringComparison]::OrdinalIgnoreCase) -and $noSign -and $noCancel -and $noReject)
    } | Sort-Object {
        $no = Get-SafeProp $_ "NUM_ORDER"
        if ($null -ne $no) { [long]$no } else { [long]999999 }
    }

    $mySign = if (@($candidates).Count -gt 0) { @($candidates)[0] } else { $null }
    if ($null -eq $mySign) {
        throw "Không tìm thấy lượt ký đang chờ của tài khoản '$loginName' trên văn bản này (có thể đã ký, đã hủy hoặc bị từ chối)."
    }

    $pageNumVal = Get-SafeProp $mySign "PAGE_NUMBER"
    $maxPageVal = Get-SafeProp $mySign "MAX_PAGE_NUMBER"
    $coorXVal = Get-SafeProp $mySign "COOR_X_RECTANGLE"
    $coorYVal = Get-SafeProp $mySign "COOR_Y_RECTANGLE"

    $pageNum = if ($null -ne $pageNumVal) { [int]$pageNumVal } else { 0 }
    $maxPage = if ($null -ne $maxPageVal) { [int]$maxPageVal } else { $pageNum }
    if ($pageNum -le 0 -or $null -eq $coorXVal -or $null -eq $coorYVal) {
        throw "Văn bản này chưa có sẵn tọa độ ký trên EMR. Vui lòng mở trực tiếp trên HIS Desktop để đặt vị trí chữ ký và ký an toàn."
    }

    $signId = [long](Get-SafeProp $mySign "ID")
    $roomCode = ([string](Get-SafeProp $mySign "ROOM_CODE")).Trim()
    $roomTypeCode = ([string](Get-SafeProp $mySign "ROOM_TYPE_CODE")).Trim()

    $apiData = @{
        EmrDocumentId    = [long]$DocumentId
        EmrSignId        = $signId
        IsSignElectronic = [bool]$UseElectronicSign
        RoomCode         = $roomCode
        RoomTypeCode     = $roomTypeCode
        PointSign        = @{
            CoorXRectangle = [float]$coorXVal
            CoorYRectangle = [float]$coorYVal
            PageNumber     = $pageNum
            MaxPageNumber  = $maxPage
        }
    }

    $res = Invoke-InventecPost -Session $Session -BaseUri $emrUri -UriPath "api/EmrSign/SignPdfHsm" -ApiData $apiData
    if (-not $res -or -not $res.Success) {
        $msgs = New-Object System.Collections.Generic.List[string]
        $paramObj = Get-SafeProp $res "Param"
        if ($paramObj) {
            $m = Get-SafeProp $paramObj "Messages"
            if ($m) { foreach ($item in @($m)) { if ($item) { [void]$msgs.Add([string]$item) } } }
            $bc = Get-SafeProp $paramObj "BugCodes"
            if ($bc) { foreach ($item in @($bc)) { if ($item) { [void]$msgs.Add("[$item]") } } }
        }
        $detail = if ($msgs.Count -gt 0) { $msgs -join "; " } else { "Máy chủ EMR từ chối yêu cầu ký HSM." }
        throw "Ký số thất bại: $detail"
    }
    return $res
}

function Get-XlsxColLetters {
    param([int]$Index)
    $s = ""
    $n = $Index
    while ($n -gt 0) {
        $rem = [int](($n - 1) % 26)
        $s = [string][char]([int]65 + $rem) + $s
        $n = [int][Math]::Floor(($n - 1) / 26)
    }
    return $s
}

function Escape-XlsxXmlText {
    param([AllowEmptyString()][string]$Text)
    if ($null -eq $Text) { return "" }
    $clean = [regex]::Replace($Text, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '')
    return [System.Security.SecurityElement]::Escape($clean)
}

function Export-AuditResultsXlsx {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$OutputPath,
        [AllowEmptyCollection()][object[]]$DocumentRows = @(),
        [AllowEmptyCollection()][object[]]$SummaryRows = @(),
        [AllowEmptyCollection()][object[]]$CrossCheckRows = @()
    )

    $sharedList = New-Object System.Collections.Generic.List[string]
    $sharedMap = @{}
    $totalStringRefs = 0

    $addShared = {
        param([AllowEmptyString()][string]$Text)
        $val = if ($null -eq $Text) { "" } else { $Text }
        $totalStringRefs++
        if ($sharedMap.ContainsKey($val)) {
            return $sharedMap[$val]
        }
        $idx = $sharedList.Count
        [void]$sharedList.Add($val)
        $sharedMap[$val] = $idx
        return $idx
    }

    $buildSheet = {
        param([object[]]$Cols, [object[]]$Rows, [bool]$Selected)
        $colCount = $Cols.Count
        $lastCol = Get-XlsxColLetters -Index $colCount
        $totalRows = 1 + @($Rows).Count
        $selAttr = if ($Selected) { 'tabSelected="1" ' } else { '' }

        $sb = New-Object System.Text.StringBuilder
        [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
        [void]$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
        [void]$sb.Append("<dimension ref=`"A1:$lastCol$totalRows`"/>")
        [void]$sb.Append("<sheetViews><sheetView ${selAttr}workbookViewId=`"0`"><pane ySplit=`"1`" topLeftCell=`"A2`" activePane=`"bottomLeft`" state=`"frozen`"/></sheetView></sheetViews>")
        [void]$sb.Append('<sheetFormatPr defaultRowHeight="20"/>')
        [void]$sb.Append('<cols>')
        for ($ci = 0; $ci -lt $colCount; $ci++) {
            [void]$sb.Append("<col min=`"$($ci + 1)`" max=`"$($ci + 1)`" width=`"$($Cols[$ci].Width)`" customWidth=`"1`"/>")
        }
        [void]$sb.Append('</cols><sheetData>')

        # Header row
        [void]$sb.Append('<row r="1" ht="28" customHeight="1">')
        for ($ci = 0; $ci -lt $colCount; $ci++) {
            $ref = "$(Get-XlsxColLetters ($ci + 1))1"
            $idx = & $addShared $Cols[$ci].Header
            [void]$sb.Append("<c r=`"$ref`" s=`"1`" t=`"s`"><v>$idx</v></c>")
        }
        [void]$sb.Append('</row>')

        $rowList = @($Rows)
        for ($ri = 0; $ri -lt $rowList.Count; $ri++) {
            $rowObj = $rowList[$ri]
            $rowNum = $ri + 2
            $isAlt = (($rowNum % 2) -eq 1)
            [void]$sb.Append("<row r=`"$rowNum`">")
            for ($ci = 0; $ci -lt $colCount; $ci++) {
                $colSpec = $Cols[$ci]
                $ref = "$(Get-XlsxColLetters ($ci + 1))$rowNum"
                $val = if ($colSpec.Key -eq "_STT") { $ri + 1 } else { Get-SafeProp $rowObj $colSpec.Key }
                $styleId = if ($colSpec.Align -eq "Center") {
                    if ($isAlt) { 7 } else { 6 }
                } elseif ($colSpec.Wrap) {
                    if ($isAlt) { 5 } else { 4 }
                } else {
                    if ($isAlt) { 3 } else { 2 }
                }

                if ($colSpec.Type -eq "Number" -and $null -ne $val -and "$val" -ne "") {
                    [void]$sb.Append("<c r=`"$ref`" s=`"$styleId`"><v>$val</v></c>")
                } else {
                    $strVal = if ($null -eq $val) { "" } else { [string]$val }
                    if ([string]::IsNullOrEmpty($strVal)) {
                        [void]$sb.Append("<c r=`"$ref`" s=`"$styleId`"/>")
                    } else {
                        $idx = & $addShared $strVal
                        [void]$sb.Append("<c r=`"$ref`" s=`"$styleId`" t=`"s`"><v>$idx</v></c>")
                    }
                }
            }
            [void]$sb.Append('</row>')
        }
        [void]$sb.Append("</sheetData><autoFilter ref=`"A1:$lastCol$totalRows`"/></worksheet>")
        return $sb.ToString()
    }

    $docCols = @(
        @{ Header = "STT"; Key = "_STT"; Width = 6; Type = "Number"; Align = "Center"; Wrap = $false },
        @{ Header = "Trạng thái"; Key = "TrangThai"; Width = 15; Type = "String"; Align = "Center"; Wrap = $false },
        @{ Header = "Đến lượt tôi"; Key = "IsMyTurnText"; Width = 13; Type = "String"; Align = "Center"; Wrap = $false },
        @{ Header = "Mã hồ sơ"; Key = "TreatmentCode"; Width = 16; Type = "String"; Align = "Center"; Wrap = $false },
        @{ Header = "Mã BN"; Key = "PatientCode"; Width = 14; Type = "String"; Align = "Center"; Wrap = $false },
        @{ Header = "Họ và tên"; Key = "HoTen"; Width = 24; Type = "String"; Align = "Left"; Wrap = $false },
        @{ Header = "Đợt điều trị"; Key = "DotDieuTri"; Width = 34; Type = "String"; Align = "Center"; Wrap = $true },
        @{ Header = "Mục rà soát"; Key = "MatchedRule"; Width = 28; Type = "String"; Align = "Left"; Wrap = $true },
        @{ Header = "Mã văn bản"; Key = "DocumentCode"; Width = 14; Type = "String"; Align = "Center"; Wrap = $false },
        @{ Header = "Tên văn bản EMR"; Key = "DocumentName"; Width = 40; Type = "String"; Align = "Left"; Wrap = $true },
        @{ Header = "Người chưa ký"; Key = "UnSignersDisplay"; Width = 28; Type = "String"; Align = "Left"; Wrap = $true },
        @{ Header = "Đang chờ ký"; Key = "NextSigner"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
        @{ Header = "Phòng chờ"; Key = "NextRoom"; Width = 24; Type = "String"; Align = "Left"; Wrap = $true },
        @{ Header = "Từ chối / Lý do"; Key = "RejectInfo"; Width = 34; Type = "String"; Align = "Left"; Wrap = $true },
        @{ Header = "Ngày tạo"; Key = "CreateTime"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false }
    )

    $docExportRows = @(@($DocumentRows) | ForEach-Object {
        $d = $_
        [PSCustomObject]@{
            TrangThai        = Get-SafeProp $d "TrangThai"
            IsMyTurnText     = if (Get-SafeProp $d "IsMyTurn") { "Có" } else { "Không" }
            TreatmentCode    = [string](Get-SafeProp $d "TreatmentCode")
            PatientCode      = [string](Get-SafeProp $d "PatientCode")
            HoTen            = Get-SafeProp $d "HoTen"
            DotDieuTri       = Get-SafeProp $d "DotDieuTri"
            MatchedRule      = Get-SafeProp $d "MatchedRule"
            DocumentCode     = [string](Get-SafeProp $d "DocumentCode")
            DocumentName     = Get-SafeProp $d "DocumentName"
            UnSignersDisplay = Get-SafeProp $d "UnSignersDisplay"
            NextSigner       = Get-SafeProp $d "NextSigner"
            NextRoom         = Get-SafeProp $d "NextRoom"
            RejectInfo       = Get-SafeProp $d "RejectInfo"
            CreateTime       = Get-SafeProp $d "CreateTime"
        }
    })

    $sumCols = @(
        @{ Header = "STT"; Key = "_STT"; Width = 6; Type = "Number"; Align = "Center"; Wrap = $false },
        @{ Header = "Mã hồ sơ"; Key = "TreatmentCode"; Width = 16; Type = "String"; Align = "Center"; Wrap = $false },
        @{ Header = "Mã BN"; Key = "PatientCode"; Width = 14; Type = "String"; Align = "Center"; Wrap = $false },
        @{ Header = "Họ và tên"; Key = "HoTen"; Width = 24; Type = "String"; Align = "Left"; Wrap = $false },
        @{ Header = "Vào viện"; Key = "VaoVien"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
        @{ Header = "Ra viện"; Key = "RaVien"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
        @{ Header = "Khoa"; Key = "Khoa"; Width = 24; Type = "String"; Align = "Left"; Wrap = $true },
        @{ Header = "Tổng VB EMR"; Key = "TotalEmrDocs"; Width = 13; Type = "Number"; Align = "Center"; Wrap = $false },
        @{ Header = "Khớp danh mục"; Key = "MatchedDocs"; Width = 14; Type = "Number"; Align = "Center"; Wrap = $false },
        @{ Header = "Thiếu chữ ký"; Key = "MissingSignCount"; Width = 14; Type = "Number"; Align = "Center"; Wrap = $false },
        @{ Header = "Từ chối / Lỗi"; Key = "RejectedCount"; Width = 14; Type = "Number"; Align = "Center"; Wrap = $false },
        @{ Header = "Trạng thái hồ sơ"; Key = "TrangThaiHoSo"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false }
    )

    $s1Xml = & $buildSheet $docCols $docExportRows $true
    $crossCols = @(
        @{ Header = "STT"; Key = "_STT"; Width = 6; Type = "Number"; Align = "Center"; Wrap = $false },
        @{ Header = "Mã hồ sơ"; Key = "TreatmentCode"; Width = 16; Type = "String"; Align = "Center"; Wrap = $false },
        @{ Header = "Mã BN"; Key = "PatientCode"; Width = 14; Type = "String"; Align = "Center"; Wrap = $false },
        @{ Header = "Họ và tên"; Key = "HoTen"; Width = 24; Type = "String"; Align = "Left"; Wrap = $false },
        @{ Header = "Ngày phát sinh"; Key = "NgayPhatSinh"; Width = 15; Type = "String"; Align = "Center"; Wrap = $false },
        @{ Header = "Loại kiểm tra"; Key = "LoaiKiemTra"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
        @{ Header = "Quy tắc"; Key = "QuyTac"; Width = 15; Type = "String"; Align = "Center"; Wrap = $false },
        @{ Header = "Căn cứ phát hiện"; Key = "CanCu"; Width = 44; Type = "String"; Align = "Left"; Wrap = $true },
        @{ Header = "Kết quả"; Key = "KetQua"; Width = 34; Type = "String"; Align = "Left"; Wrap = $true }
    )

    $s2Xml = & $buildSheet $sumCols @($SummaryRows) $false
    $s3Xml = & $buildSheet $crossCols @($CrossCheckRows) $false

    $ssSb = New-Object System.Text.StringBuilder
    [void]$ssSb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$ssSb.Append("<sst xmlns=`"http://schemas.openxmlformats.org/spreadsheetml/2006/main`" count=`"$totalStringRefs`" uniqueCount=`"$($sharedList.Count)`">")
    foreach ($s in $sharedList) {
        $esc = Escape-XlsxXmlText -Text $s
        if ($s.StartsWith(" ") -or $s.EndsWith(" ")) {
            [void]$ssSb.Append("<si><t xml:space=`"preserve`">$esc</t></si>")
        } else {
            [void]$ssSb.Append("<si><t>$esc</t></si>")
        }
    }
    [void]$ssSb.Append('</sst>')

    $contentTypesXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>
'@

    $relsXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
'@

    $workbookXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="ChiTiet_ThieuKy" sheetId="1" r:id="rId1"/>
    <sheet name="TongHop_HoSo" sheetId="2" r:id="rId2"/>
    <sheet name="Thieu_ChungTu_TheoNgay" sheetId="3" r:id="rId3"/>
  </sheets>
</workbook>
'@

    $workbookRelsXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>
'@

    $stylesXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Segoe UI"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Segoe UI"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF0E7490"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="8">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
  </cellXfs>
</styleSheet>
'@

    $outDir = Split-Path -Parent $OutputPath
    if (-not [string]::IsNullOrWhiteSpace($outDir) -and -not (Test-Path -LiteralPath $outDir)) {
        New-Item -ItemType Directory -Path $outDir -Force | Out-Null
    }

    $tmpPath = "$OutputPath.tmp.xlsx"
    if (Test-Path -LiteralPath $tmpPath) { Remove-Item -LiteralPath $tmpPath -Force }
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    $zip = [System.IO.Compression.ZipFile]::Open($tmpPath, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        $entries = @{
            "[Content_Types].xml"        = $contentTypesXml
            "_rels/.rels"                = $relsXml
            "xl/workbook.xml"            = $workbookXml
            "xl/_rels/workbook.xml.rels" = $workbookRelsXml
            "xl/styles.xml"              = $stylesXml
            "xl/sharedStrings.xml"       = $ssSb.ToString()
            "xl/worksheets/sheet1.xml"   = $s1Xml
            "xl/worksheets/sheet2.xml"   = $s2Xml
            "xl/worksheets/sheet3.xml"   = $s3Xml
        }
        foreach ($kv in $entries.GetEnumerator()) {
            $e = $zip.CreateEntry($kv.Key, [System.IO.Compression.CompressionLevel]::Optimal)
            $sw = New-Object System.IO.StreamWriter($e.Open(), $utf8NoBom)
            $sw.Write($kv.Value)
            $sw.Close()
        }
    } finally {
        $zip.Dispose()
    }
    Move-Item -LiteralPath $tmpPath -Destination $OutputPath -Force
}

function ConvertFrom-XlsxColLetters {
    param([Parameter(Mandatory = $true)][string]$CellRef)
    $letters = ""
    foreach ($ch in $CellRef.ToCharArray()) {
        if ([char]::IsLetter($ch)) {
            $letters += [char]::ToUpperInvariant($ch)
        } else {
            break
        }
    }
    if ([string]::IsNullOrEmpty($letters)) { return 0 }
    $idx = 0
    foreach ($ch in $letters.ToCharArray()) {
        $idx = ($idx * 26) + ([int][char]$ch - 64)
    }
    return $idx
}

function Read-XlsxSharedStrings {
    param($Zip)
    $entry = $Zip.Entries | Where-Object { $_.FullName -eq "xl/sharedStrings.xml" } | Select-Object -First 1
    if ($null -eq $entry) { return @() }
    $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    try {
        [xml]$ssXml = $sr.ReadToEnd()
    } finally {
        $sr.Close()
    }
    $list = New-Object System.Collections.Generic.List[string]
    $ns = New-Object System.Xml.XmlNamespaceManager($ssXml.NameTable)
    $ns.AddNamespace("m", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
    $siNodes = $ssXml.SelectNodes("//m:sst/m:si", $ns)
    if ($siNodes) {
        foreach ($si in $siNodes) {
            $tNodes = $si.SelectNodes(".//m:t", $ns)
            if ($tNodes -and $tNodes.Count -gt 0) {
                $sb = New-Object System.Text.StringBuilder
                foreach ($tn in $tNodes) {
                    [void]$sb.Append($tn.InnerText)
                }
                [void]$list.Add($sb.ToString())
            } else {
                [void]$list.Add("")
            }
        }
    }
    return $list.ToArray()
}

function Get-XlsxSheetEntries {
    param($Zip)
    $wbEntry = $Zip.Entries | Where-Object { $_.FullName -eq "xl/workbook.xml" } | Select-Object -First 1
    $relsEntry = $Zip.Entries | Where-Object { $_.FullName -eq "xl/_rels/workbook.xml.rels" } | Select-Object -First 1
    if ($null -eq $wbEntry -or $null -eq $relsEntry) {
        throw "File Excel không hợp lệ (thiếu xl/workbook.xml hoặc workbook.xml.rels)."
    }

    $sr = New-Object System.IO.StreamReader($wbEntry.Open(), [System.Text.Encoding]::UTF8)
    try { [xml]$wbXml = $sr.ReadToEnd() } finally { $sr.Close() }

    $sr = New-Object System.IO.StreamReader($relsEntry.Open(), [System.Text.Encoding]::UTF8)
    try { [xml]$relsXml = $sr.ReadToEnd() } finally { $sr.Close() }

    $relMap = @{}
    $relsNs = New-Object System.Xml.XmlNamespaceManager($relsXml.NameTable)
    $relsNs.AddNamespace("p", "http://schemas.openxmlformats.org/package/2006/relationships")
    $relNodes = $relsXml.SelectNodes("//p:Relationship", $relsNs)
    if ($relNodes) {
        foreach ($rn in $relNodes) {
            $id = $rn.GetAttribute("Id")
            $target = $rn.GetAttribute("Target")
            if (-not [string]::IsNullOrWhiteSpace($id) -and -not [string]::IsNullOrWhiteSpace($target)) {
                $norm = $target.Replace('\', '/').TrimStart('/')
                if (-not $norm.StartsWith("xl/", [System.StringComparison]::OrdinalIgnoreCase)) {
                    $norm = "xl/$norm"
                }
                $relMap[$id] = $norm
            }
        }
    }

    $wbNs = New-Object System.Xml.XmlNamespaceManager($wbXml.NameTable)
    $wbNs.AddNamespace("m", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
    $wbNs.AddNamespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
    $sheetNodes = $wbXml.SelectNodes("//m:sheets/m:sheet", $wbNs)
    $sheets = New-Object System.Collections.Generic.List[object]
    if ($sheetNodes) {
        foreach ($sn in $sheetNodes) {
            $name = $sn.GetAttribute("name")
            $rid = $sn.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
            if ($rid -and $relMap.ContainsKey($rid)) {
                [void]$sheets.Add([PSCustomObject]@{
                    Name   = $name
                    Target = $relMap[$rid]
                })
            }
        }
    }
    return $sheets.ToArray()
}

function Get-XlsxCellText {
    param($CellNode, [string[]]$SharedStrings, $Ns)
    $cellType = $CellNode.GetAttribute("t")
    if ($cellType -eq "inlineStr") {
        $tNodes = $CellNode.SelectNodes(".//m:is//m:t", $Ns)
        if ($tNodes -and $tNodes.Count -gt 0) {
            $sb = New-Object System.Text.StringBuilder
            foreach ($tn in $tNodes) { [void]$sb.Append($tn.InnerText) }
            return $sb.ToString().Trim()
        }
        return ""
    }
    $vNode = $CellNode.SelectSingleNode("m:v", $Ns)
    if ($null -eq $vNode) { return "" }
    $raw = [string]$vNode.InnerText
    if ($cellType -eq "s") {
        $idx = 0
        if ([int]::TryParse($raw, [ref]$idx) -and $idx -ge 0 -and $idx -lt $SharedStrings.Count) {
            return $SharedStrings[$idx].Trim()
        }
        return ""
    }
    return $raw.Trim()
}

function Read-XlsxSheetRows {
    param(
        $Zip,
        [string]$Target,
        [string[]]$SharedStrings,
        [int]$MaxRows = 0
    )
    $entry = $Zip.Entries | Where-Object { $_.FullName.Equals($Target, [System.StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1
    if ($null -eq $entry) { return @() }
    $sr = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    try {
        [xml]$sheetXml = $sr.ReadToEnd()
    } finally {
        $sr.Close()
    }
    $ns = New-Object System.Xml.XmlNamespaceManager($sheetXml.NameTable)
    $ns.AddNamespace("m", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
    $rowNodes = $sheetXml.SelectNodes("//m:sheetData/m:row", $ns)
    $rows = New-Object System.Collections.Generic.List[object]
    $maxCol = 0

    if ($rowNodes) {
        $autoRow = 0
        foreach ($rn in $rowNodes) {
            $autoRow++
            $rowCells = @{}
            $cNodes = $rn.SelectNodes("m:c", $ns)
            $seqCol = 0
            if ($cNodes) {
                foreach ($cn in $cNodes) {
                    $ref = $cn.GetAttribute("r")
                    $colIdx = if (-not [string]::IsNullOrWhiteSpace($ref)) {
                        ConvertFrom-XlsxColLetters -CellRef $ref
                    } else {
                        $seqCol + 1
                    }
                    if ($colIdx -le 0) { $colIdx = $seqCol + 1 }
                    $seqCol = $colIdx
                    if ($colIdx -gt $maxCol) { $maxCol = $colIdx }
                    $val = Get-XlsxCellText -CellNode $cn -SharedStrings $SharedStrings -Ns $ns
                    $rowCells[$colIdx] = $val
                }
            }
            [void]$rows.Add($rowCells)
            if ($MaxRows -gt 0 -and $rows.Count -ge $MaxRows) { break }
        }
    }

    return [PSCustomObject]@{
        MaxCol = $maxCol
        Rows   = $rows.ToArray()
    }
}

function Get-ExcelWorkbookInfo {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$ExcelPath
    )
    if (-not (Test-Path -LiteralPath $ExcelPath)) {
        throw "Không tìm thấy file Excel: $ExcelPath"
    }
    $tmpCopy = Join-Path ([System.IO.Path]::GetTempPath()) ("his_audit_xlsx_" + [Guid]::NewGuid().ToString("N") + ".xlsx")
    Copy-Item -LiteralPath $ExcelPath -Destination $tmpCopy -Force
    $zip = $null
    try {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($tmpCopy)
        $sharedStrings = @(Read-XlsxSharedStrings -Zip $zip)
        $sheetList = @(Get-XlsxSheetEntries -Zip $zip)
        if ($sheetList.Count -eq 0) {
            throw "File Excel không có sheet nào."
        }

        $resultSheets = New-Object System.Collections.Generic.List[object]
        foreach ($sh in $sheetList) {
            $data = Read-XlsxSheetRows -Zip $zip -Target $sh.Target -SharedStrings $sharedStrings -MaxRows 8
            $maxCol = [int]$data.MaxCol
            $previewRows = @($data.Rows)
            $cols = New-Object System.Collections.Generic.List[object]
            $firstRow = if ($previewRows.Count -gt 0) { $previewRows[0] } else { @{} }

            for ($c = 1; $c -le $maxCol; $c++) {
                $colLetter = Get-XlsxColLetters -Index $c
                $header = if ($firstRow.ContainsKey($c)) { [string]$firstRow[$c] } else { "" }
                $label = if (-not [string]::IsNullOrWhiteSpace($header)) { "Cột $colLetter - $header" } else { "Cột $colLetter" }
                $samples = New-Object System.Collections.Generic.List[string]
                for ($r = 0; $r -lt $previewRows.Count; $r++) {
                    $rc = $previewRows[$r]
                    if ($rc.ContainsKey($c)) {
                        [void]$samples.Add([string]$rc[$c])
                    } else {
                        [void]$samples.Add("")
                    }
                }
                [void]$cols.Add([PSCustomObject]@{
                    Index   = $c
                    Letter  = $colLetter
                    Header  = $header
                    Label   = $label
                    Samples = $samples.ToArray()
                })
            }

            [void]$resultSheets.Add([PSCustomObject]@{
                Name    = $sh.Name
                Target  = $sh.Target
                Columns = $cols.ToArray()
            })
        }

        return [PSCustomObject]@{
            FilePath = $ExcelPath
            Sheets   = $resultSheets.ToArray()
        }
    } finally {
        if ($null -ne $zip) { $zip.Dispose() }
        if (Test-Path -LiteralPath $tmpCopy) { Remove-Item -LiteralPath $tmpCopy -Force -ErrorAction SilentlyContinue }
    }
}

function Import-CodesFromExcel {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$ExcelPath,
        [Parameter(Mandatory = $true)][string]$SheetName,
        [Parameter(Mandatory = $true)][int]$ColumnIndex,
        [bool]$SkipHeader = $true
    )
    if (-not (Test-Path -LiteralPath $ExcelPath)) {
        throw "Không tìm thấy file Excel: $ExcelPath"
    }
    $tmpCopy = Join-Path ([System.IO.Path]::GetTempPath()) ("his_audit_xlsx_" + [Guid]::NewGuid().ToString("N") + ".xlsx")
    Copy-Item -LiteralPath $ExcelPath -Destination $tmpCopy -Force
    $zip = $null
    try {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($tmpCopy)
        $sharedStrings = @(Read-XlsxSharedStrings -Zip $zip)
        $sheetList = @(Get-XlsxSheetEntries -Zip $zip)
        $targetSheet = $sheetList | Where-Object { $_.Name -eq $SheetName } | Select-Object -First 1
        if ($null -eq $targetSheet) {
            throw "Không tìm thấy sheet '$SheetName' trong file Excel."
        }

        $data = Read-XlsxSheetRows -Zip $zip -Target $targetSheet.Target -SharedStrings $sharedStrings -MaxRows 0
        $rows = @($data.Rows)
        $startIdx = if ($SkipHeader) { 1 } else { 0 }
        $rawList = New-Object System.Collections.Generic.List[string]
        for ($i = $startIdx; $i -lt $rows.Count; $i++) {
            $rc = $rows[$i]
            if ($rc.ContainsKey($ColumnIndex)) {
                $v = ([string]$rc[$ColumnIndex]).Trim()
                if (-not [string]::IsNullOrWhiteSpace($v)) {
                    [void]$rawList.Add($v)
                }
            }
        }
        return @(Split-BulkCodes -RawText ($rawList -join "`n"))
    } finally {
        if ($null -ne $zip) { $zip.Dispose() }
        if (Test-Path -LiteralPath $tmpCopy) { Remove-Item -LiteralPath $tmpCopy -Force -ErrorAction SilentlyContinue }
    }
}

Export-ModuleMember -Function @(
    'Get-AuditRules',
    'Format-PatientCode',
    'Split-BulkCodes',
    'Format-SignerDisplay',
    'Test-IsUserInSignerList',
    'Resolve-AuditTreatments',
    'Get-MatchedRuleName',
    'Invoke-TreatmentSignatureAudit',
    'Get-EmrDocumentPreviewPdf',
    'Invoke-EmrSignDocumentHsm',
    'Export-AuditResultsXlsx',
    'Get-ExcelWorkbookInfo',
    'Import-CodesFromExcel',
    'Get-AllEmrDocuments',
    'Get-EmrDocumentDayKey',
    'Test-DayMatchInSet',
    'Invoke-TreatmentCrossCheckAudit'
)
