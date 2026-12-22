function Invoke-RjRbRestMethodGraph {
    [CmdletBinding()]
    param (
        [string] $Resource,
        [string[]] $UriQueryParam = @(),
        [string] $UriQueryRaw,
        [string] $OdFilter,
        [string] $OdSelect,
        [int] $OdTop,
        [Microsoft.PowerShell.Commands.WebRequestMethod] $Method = [Microsoft.PowerShell.Commands.WebRequestMethod]::Default,
        [Collections.IDictionary] $Headers,
        [object] $Body,
        [string] $InFile,
        [string] $ContentType,
        [switch] $Beta,
        [Nullable[bool]] $ReturnValueProperty,
        [switch] $FollowPaging,
        [Management.Automation.ActionPreference] $NotFoundAction
    )

    $invokeArguments = rjRbGetParametersFiltered -exclude 'Beta'

    $invokeArguments['Uri'] = "https://graph.microsoft.com/$(if($Beta) {'beta'} else {'v1.0'})"

    if (-not $Headers -and (Test-Path Variable:Script:RjRbGraphAuthHeaders)) {
        $invokeArguments['Headers'] = $Script:RjRbGraphAuthHeaders
    }

    Invoke-RjRbRestMethod -JsonEncodeBody @invokeArguments
}

function Invoke-RjRbRestMethodDefenderATP {
    [CmdletBinding()]
    param (
        [string] $Resource,
        [string[]] $UriQueryParam = @(),
        [string] $UriQueryRaw,
        [string] $OdFilter,
        [string] $OdSelect,
        [int] $OdTop,
        [Microsoft.PowerShell.Commands.WebRequestMethod] $Method = [Microsoft.PowerShell.Commands.WebRequestMethod]::Default,
        [Collections.IDictionary] $Headers,
        [object] $Body,
        [string] $InFile,
        [string] $ContentType,
        [Nullable[bool]] $ReturnValueProperty,
        [switch] $FollowPaging,
        [Management.Automation.ActionPreference] $NotFoundAction
    )

    $invokeArguments = rjRbGetParametersFiltered

    $invokeArguments['Uri'] = "https://api.securitycenter.microsoft.com/api"

    if (-not $Headers -and (Test-Path Variable:Script:RjRbDefenderATPAuthHeaders)) {
        $invokeArguments['Headers'] = $Script:RjRbDefenderATPAuthHeaders
    }

    Invoke-RjRbRestMethod -JsonEncodeBody @invokeArguments
}

function Invoke-RjRbRestMethod {
    [CmdletBinding()]
    param (
        [Microsoft.PowerShell.Commands.WebRequestMethod] $Method = [Microsoft.PowerShell.Commands.WebRequestMethod]::Default,
        [uri] $Uri,
        [Alias('Resource')][string] $UriSuffix,
        [string[]] $UriQueryParam = @(),
        [string] $UriQueryRaw,
        [string] $OdFilter,
        [string] $OdSelect,
        [int] $OdTop,
        [Collections.IDictionary] $Headers,
        [object] $Body,
        [switch] $JsonEncodeBody,
        [string] $InFile,
        [string] $ContentType,
        [Management.Automation.ActionPreference] $NotFoundAction,
        [switch] $FollowPaging,
        [Nullable[bool]] $ReturnValueProperty
    )

    $invokeArguments = rjRbGetParametersFiltered -exclude 'UriSuffix', 'UriQueryParam', 'UriQueryRaw', 'OdFilter', 'OdSelect', 'OdTop', 'FollowPaging', 'ReturnValueProperty'

    $uriBuilder = [UriBuilder]::new($Uri)
    function appendToQuery([string] $newQueryOrParamName, [object] $paramValue <# [string] would never be $null #>, [switch] $split, [switch] $skipEmpty) {
        if ($split) {
            $splitPos = $newQueryOrParamName.IndexOf('=')
            $paramValue = $newQueryOrParamName.Substring($splitPos + 1)
            $newQueryOrParamName = $newQueryOrParamName.Substring(0, $splitPos)
        }
        if ($skipEmpty -and (-not $paramValue)) {
            return
        }
        if ($null -ne $paramValue) {
            $newQueryOrParamName += "=$([Web.HttpUtility]::UrlEncode($paramValue))"
        }
        if (-not $uriBuilder.Query) {
            $uriBuilder.Query = $newQueryOrParamName
        }
        else {
            $uriBuilder.Query = $uriBuilder.Query.TrimStart('?') + "&" + $newQueryOrParamName
        }
    }

    if ($UriSuffix) { $uriBuilder.Path += $UriSuffix }
    if ($UriQueryRaw) { appendToQuery $UriQueryRaw }
    $UriQueryParam | Foreach-Object { appendToQuery $_ -split }
    $PSBoundParameters.Keys -ilike 'Od*' | Foreach-Object { appendToQuery "`$$($_.Substring(2).ToLower())" $PSBoundParameters[$_] -skipEmpty }

    $invokeArguments['Uri'] = $uriBuilder.Uri

    $result = invokeRjRbRestMethodInternal @invokeArguments

    if ($null -ne $result) {

        if ($FollowPaging -and $result.PSObject.Properties['value']) {
            # successively release results to PS pipeline
            Write-Output $result.value
            $invokeNextLinkArguments = rjRbGetParametersFiltered -sourceValues $invokeArguments -include 'Method', 'Headers'
            while ($result.PSObject.Properties['@odata.nextLink'] -and $result.PSObject.Properties['value']) {
                $invokeNextLinkArguments['Uri'] = $result.'@odata.nextLink'
                $result = invokeRjRbRestMethodInternal @invokeNextLinkArguments
                Write-Output $result.value
            }
            return # result has already been return using Write-Output
        }

        if (($ReturnValueProperty -eq $true) -or (($ReturnValueProperty -ne $false) -and $result.PSObject.Properties['value'])) {
            $result = $result.value
        }

    }

    return $result
}

function invokeRjRbRestMethodInternal {
    [CmdletBinding()]
    param (
        [Microsoft.PowerShell.Commands.WebRequestMethod] $Method = [Microsoft.PowerShell.Commands.WebRequestMethod]::Default,
        [uri] $Uri,
        [Collections.IDictionary] $Headers,
        [object] $Body,
        [switch] $JsonEncodeBody,
        [string] $InFile,
        [string] $ContentType,
        [int] $ThrottleMaxTries = 3,
        [Management.Automation.ActionPreference] $NotFoundAction
    )

    $invokeArguments = rjRbGetParametersFiltered -exclude 'JsonEncodeBody', 'ThrottleMaxTries', 'NotFoundAction'

    if ($Method -eq [Microsoft.PowerShell.Commands.WebRequestMethod]::Default) {
        if ($Body) {
            $invokeArguments['Method'] = [Microsoft.PowerShell.Commands.WebRequestMethod]::Post
        }
        elseif ($InFile) {
            $invokeArguments['Method'] = [Microsoft.PowerShell.Commands.WebRequestMethod]::Put
        }
        else {
            $invokeArguments['Method'] = [Microsoft.PowerShell.Commands.WebRequestMethod]::Get
        }
    }

    if ($JsonEncodeBody -and $Body -and (-not ($Body -is [byte[]] -or $Body -is [IO.Stream]))) {
        # need to explicetly set charset in ContentType for Invoke-RestMethod to detect it and to correctly encode JSON string
        $invokeArguments['ContentType'] = "application/json; charset=UTF-8"
        $invokeArguments['Body'] = $Body | ConvertTo-Json -Depth 20
    }
    if ($InFile -and -not $ContentType) {
        # [System.Web.MimeMapping] exists in Windows PowerShell 5.1 (.NET Framework) only
        $mimeMappingType = 'System.Web.MimeMapping' -as [type]
        $invokeArguments['ContentType'] = $(if ($mimeMappingType) { $mimeMappingType::GetMimeMapping($InFile) } else { 'application/octet-stream' })
    }

    # remove empty string parameters since they will never be $null but empty only
    @('InFile', 'ContentType') | Where-Object { $invokeArguments.ContainsKey($_) -and $invokeArguments[$_] -eq [string]::Empty } | `
        ForEach-Object { $invokeArguments.Remove($_) }

    $invokeArguments['UseBasicParsing'] = $true

    Write-RjRbDebug "Invoke-RestMethod arguments" $invokeArguments

    $tryCount = 0
    do {

        $tryCount++
        $result = $null # Write-Error down below might not be terminating
        try {
            $result = Invoke-RestMethod @invokeArguments
        }

        catch {
            $isWebException = $_.Exception -is [Net.WebException]

            # Windows PowerShell 5.1 throws a WebException, PowerShell 7 an HttpResponseException; both carry the HTTP
            # response in their Response property (looked up via PSObject to stay StrictMode-safe)
            $httpResponse = $null
            if ($_.Exception.PSObject.Properties['Response']) { $httpResponse = $_.Exception.Response }
            $httpStatusCode = 0
            if ($httpResponse -and $httpResponse.PSObject.Properties['StatusCode']) { $httpStatusCode = [int]$httpResponse.StatusCode }

            # 429 (throttled) and 503/504 (temporarily unavailable) are retried like the Graph SDK does; 500 is not
            $isThrottled = $httpStatusCode -in @(429, 503, 504) # .NET 4.7 does not (yet) contain [Net.HttpStatusCode]::TooManyRequests
            if ($isThrottled -and $tryCount -lt $ThrottleMaxTries) {
                $retryAfter = getRjRbRetryAfterSeconds $httpResponse

                Write-RjRbLog "Request has been throttled or the service is unavailable (http status $httpStatusCode). Delaying for $retryAfter seconds and then trying again (this was try $tryCount of $ThrottleMaxTries)."
                Start-Sleep -Seconds $retryAfter

                continue # retry
            }

            $isNotFound = $httpStatusCode -eq [int][Net.HttpStatusCode]::NotFound
            $errorAction = $(if ($isNotFound -and $null -ne $NotFoundAction) { $NotFoundAction } else { $ErrorActionPreference })

            # no need to write error details to log on SilentlyContinue or Ignore
            if ($errorAction -notin @([Management.Automation.ActionPreference]::SilentlyContinue, [Management.Automation.ActionPreference]::Ignore)) {

                # avoid dumping full credentials outside of debug (use .Clone() to ensure to _not_ modify args for subsequent uses)
                $invokeArgsSanitized = $invokeArguments.Clone()
                if ($invokeArgsSanitized['Headers'] -and $invokeArgsSanitized['Headers']['Authorization']) {
                    $invokeArgsSanitized['Headers'] = $invokeArgsSanitized['Headers'].Clone()
                    $invokeArgsSanitized['Headers']['Authorization'] = $invokeArgsSanitized['Headers']['Authorization'] -replace '(?s)(?<=^\S+ \S{8}).*$', '...'
                }
                # mask passwords, secrets, tokens and keys in the request body, keep the rest for debugging
                if ($null -ne $invokeArgsSanitized['Body']) {
                    $invokeArgsSanitized['Body'] = rjRbMaskSensitiveData $invokeArgsSanitized['Body']
                }
                Write-RjRbLog "Invoke-RestMethod arguments" $invokeArgsSanitized -NoDebugOnly

                # get error response if available
                if ($isWebException) {
                    $errorResponse = $null; $responseReader = $null
                    try {
                        $responseStream = $_.Exception.Response.GetResponseStream()
                        if ($responseStream) {
                            $responseReader = [IO.StreamReader]::new($responseStream)
                            $errorResponse = $responseReader.ReadToEnd()
                            $errorResponse = $errorResponse | ConvertFrom-Json
                        }
                    }
                    catch { } # ignore all errors
                    finally {
                        if ($responseReader) {
                            $responseReader.Close()
                        }
                    }
                    Write-RjRbLog "Invoke-RestMethod error response" $errorResponse
                }
                elseif ($httpResponse) {
                    # PowerShell 7 has already read the error response into ErrorDetails
                    $errorResponse = $null
                    if ($_.ErrorDetails -and $_.ErrorDetails.Message) {
                        $errorResponse = $_.ErrorDetails.Message
                        $parsedErrorResponse = $null
                        try { $parsedErrorResponse = $errorResponse | ConvertFrom-Json } catch { $parsedErrorResponse = $null }
                        if ($null -ne $parsedErrorResponse) { $errorResponse = $parsedErrorResponse } # else keep the raw text
                    }
                    Write-RjRbLog "Invoke-RestMethod error response" $errorResponse
                }
            }

            Write-Error -ErrorRecord $_ -ErrorAction $errorAction
        }

        break # always break since retries due to throttling will have already been handled above

    } while ($true) # need this for 'continue' to work

    Write-RjRbDebug "Invoke-RestMethod result" $result

    return $result
}

function getRjRbRetryAfterSeconds([object] $httpResponse) {
    # Retry-After as delta seconds or HTTP date: PowerShell 7 exposes it typed (HttpResponseMessage), Windows
    # PowerShell 5.1 as header text (HttpWebResponse). Missing or unreadable values fall back to 15 seconds.
    $seconds = 0
    try {
        $headers = $httpResponse.Headers
        if ($headers -is [Net.WebHeaderCollection]) {
            $rawValue = $headers['Retry-After']
            $parsedSeconds = 0.0
            $parsedDate = [DateTimeOffset]::MinValue
            if ([double]::TryParse($rawValue, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$parsedSeconds)) {
                $seconds = $parsedSeconds
            }
            elseif ([DateTimeOffset]::TryParse($rawValue, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$parsedDate)) {
                $seconds = ($parsedDate - [DateTimeOffset]::UtcNow).TotalSeconds
            }
        }
        elseif ($headers -and $headers.PSObject.Properties['RetryAfter'] -and $headers.RetryAfter) {
            if ($null -ne $headers.RetryAfter.Delta) { $seconds = $headers.RetryAfter.Delta.TotalSeconds }
            elseif ($null -ne $headers.RetryAfter.Date) { $seconds = ($headers.RetryAfter.Date - [DateTimeOffset]::UtcNow).TotalSeconds }
        }
    }
    catch { $seconds = 0 }
    if ($seconds -le 0) { $seconds = 15 }
    return [Math]::Ceiling($seconds)
}

function rjRbMaskSensitiveData([object] $Data, [bool] $Mask = $false, [int] $Depth = 0) {
    # Returns a copy of a request body for error logging in which every value below a key whose name contains
    # password, secret, token, key, credential or certificate (case-insensitive, e.g. passwordProfile or
    # keyCredentials) is replaced by '***'. Handles dictionaries, PSCustomObjects, arrays, JSON text and
    # form-encoded text; the caller's object is never changed and all other values stay readable.
    $sensitiveNamePattern = 'password|secret|token|key|credential|certificate'
    if ($null -eq $Data) { return $null }
    if ($Depth -gt 32) { return $(if ($Mask) { '***' } else { $Data }) }

    if ($Data -is [string]) {
        if ($Mask) { return '***' }
        if ($Data -notmatch $sensitiveNamePattern) { return $Data }
        $trimmed = $Data.Trim()
        if ($trimmed.StartsWith('{') -or $trimmed.StartsWith('[')) {
            $parsed = $null
            try { $parsed = ConvertFrom-Json -InputObject $Data } catch { $parsed = $null }
            if ($null -eq $parsed) { return '***' } # JSON-like text naming a sensitive key that cannot be parsed
            return (ConvertTo-Json -InputObject (rjRbMaskSensitiveData $parsed $false ($Depth + 1)) -Depth 20)
        }
        # form-encoded text: name=value&name=value
        return [regex]::Replace($Data, "(?i)(^|&)([^=&]*(?:$sensitiveNamePattern)[^=&]*)=[^&]*", '$1$2=***')
    }
    if ($Data -is [System.Collections.IDictionary]) {
        $copy = [ordered]@{}
        foreach ($entryKey in @($Data.Keys)) {
            $copy[$entryKey] = rjRbMaskSensitiveData $Data[$entryKey] ($Mask -or ("$entryKey" -match $sensitiveNamePattern)) ($Depth + 1)
        }
        return $copy
    }
    if ($Data -is [System.Management.Automation.PSCustomObject]) {
        $copy = [ordered]@{}
        foreach ($property in $Data.PSObject.Properties) {
            $copy[$property.Name] = rjRbMaskSensitiveData $property.Value ($Mask -or ($property.Name -match $sensitiveNamePattern)) ($Depth + 1)
        }
        return [pscustomobject]$copy
    }
    if ($Data -is [System.Collections.IEnumerable] -and -not ($Data -is [byte[]])) {
        $maskedItems = [System.Collections.Generic.List[object]]::new()
        foreach ($item in $Data) { $maskedItems.Add((rjRbMaskSensitiveData $item $Mask ($Depth + 1))) }
        return , $maskedItems.ToArray()
    }
    if ($Mask) { return '***' }
    return $Data
}

function Invoke-RjRbGraphBatch {
    <#
        .SYNOPSIS
        Sends requests to the Microsoft Graph JSON batch endpoint in chunks of 20,
        with automatic retries for throttled and temporarily failed inner requests.

        .DESCRIPTION
        The Graph $batch endpoint returns 200 for the outer call even when individual
        inner requests are throttled with status 429 or fail temporarily with 503/504.
        Those inner requests are retried after the longest Retry-After interval reported
        by the service, or with exponential backoff (10, 20, 40 seconds and so on, at most
        180) when no response carries the header; up to -MaxRetries attempts. Outer 429,
        503 and 504 responses are already retried by the Graph SDK itself.

        Building the batch requests (id, method, url and optional headers/body) stays
        with the caller - this function only handles chunking, transport and
        throttling. Responses are returned in completion order; correlate them to the
        requests via their id property.

        Requires an active Microsoft.Graph session (Connect-MgGraph); declare the
        Microsoft.Graph.Authentication module in the consuming runbook via #Requires.

        .PARAMETER Requests
        The batch request objects (id, method, url, optional headers/body).

        .PARAMETER ProgressLabel
        Label used in progress log lines, e.g. "adds" or "removes". Defaults to "requests".

        .PARAMETER ProgressInterval
        Emit a progress log line (Write-RjRbLog, verbose stream) every N batch calls
        (N * 20 requests). Defaults to 25; set 0 to disable.

        .PARAMETER MaxRetries
        Maximum retry rounds for throttled (429) or temporarily failed (503/504) inner
        requests per chunk. Defaults to 5. Requests still failing after the last round
        are returned with their last status so the caller can count them as failures.

        .PARAMETER Beta
        Use the beta endpoint (https://graph.microsoft.com/beta/$batch) instead of v1.0.

        .OUTPUTS
        System.Object[]. One response object per request (id, status, headers, body).
    #>
    param(
        [Parameter(Mandatory = $true)]
        [object[]]$Requests,

        [string]$ProgressLabel = "requests",

        [int]$ProgressInterval = 25,

        [int]$MaxRetries = 5,

        [switch]$Beta
    )

    # Graph batch API: max 20 requests per call
    $batchSize = 20
    $apiVersion = if ($Beta) { 'beta' } else { 'v1.0' }
    $batchUri = "https://graph.microsoft.com/$apiVersion/`$batch"
    $responses = [System.Collections.Generic.List[object]]::new()
    $batchNumber = 0

    for ($i = 0; $i -lt $Requests.Count; $i += $batchSize) {
        $chunk = @($Requests[$i..([Math]::Min($i + $batchSize - 1, $Requests.Count - 1))])
        $batchNumber++

        $pending = $chunk
        $attempt = 0
        while ($pending.Count -gt 0) {
            $batchBody = @{ requests = @($pending) }
            $batchResult = Invoke-MgGraphRequest -Uri $batchUri -Method POST -Body $batchBody

            # Inner requests can be throttled (429) or fail temporarily (503/504) even though the outer call succeeded
            $retryStatuses = @(429, 503, 504)
            $throttled = @($batchResult.responses | Where-Object { $_.status -in $retryStatuses })
            $final = @($batchResult.responses | Where-Object { $_.status -notin $retryStatuses })
            if ($final.Count -gt 0) {
                $responses.AddRange([object[]]$final)
            }

            if ($throttled.Count -eq 0) {
                break
            }

            $attempt++
            if ($attempt -gt $MaxRetries) {
                # Give up - the remaining throttled responses are counted as failures by the caller
                $responses.AddRange([object[]]$throttled)
                Write-RjRbLog -Message "Giving up on $($throttled.Count) request(s) still throttled or unavailable after $MaxRetries retries." -Verbose
                break
            }

            # Honor the longest Retry-After the service returned. Without one (identity protection and conditional
            # access never send it), back off exponentially as the Graph throttling guidance recommends: 10, 20,
            # 40 seconds and so on, at most 180. Index access, not dot access: under the module's StrictMode a
            # response without headers or without Retry-After would throw.
            $retryAfter = 0
            foreach ($response in $throttled) {
                $responseHeaders = $null
                if ($response -is [System.Collections.IDictionary]) { $responseHeaders = $response['headers'] }
                elseif ($response.PSObject.Properties['headers']) { $responseHeaders = $response.headers }
                $headerValue = $null
                if ($responseHeaders -is [System.Collections.IDictionary]) { $headerValue = $responseHeaders['Retry-After'] -as [int] }
                elseif ($null -ne $responseHeaders -and $responseHeaders.PSObject.Properties['Retry-After']) { $headerValue = $responseHeaders.'Retry-After' -as [int] }
                if ($headerValue -and $headerValue -gt $retryAfter) {
                    $retryAfter = $headerValue
                }
            }
            if ($retryAfter -le 0) {
                $retryAfter = [int][Math]::Min(10 * [Math]::Pow(2, $attempt - 1), 180)
            }
            Write-RjRbLog -Message "Graph throttled or could not serve $($throttled.Count) request(s) (attempt $attempt/$MaxRetries) - waiting $retryAfter seconds..." -Verbose
            Start-Sleep -Seconds $retryAfter

            $throttledIds = [System.Collections.Generic.HashSet[string]]::new([string[]]@($throttled | ForEach-Object { "$($_.id)" }))
            $pending = @($pending | Where-Object { $throttledIds.Contains("$($_.id)") })
        }

        # Progress heartbeat via the verbose log stream. Deliberately NOT Write-Output:
        # inside a value-returning function that would pollute the returned response list.
        if ($ProgressInterval -gt 0 -and $batchNumber % $ProgressInterval -eq 0) {
            Write-RjRbLog -Message "Invoke-RjRbGraphBatch: processed $([Math]::Min($i + $batchSize, $Requests.Count)) of $($Requests.Count) $ProgressLabel..." -Verbose
        }
    }

    return $responses
}

function getRjRbGraphErrorInfo([Exception] $Exception) {
    # Status code and Retry-After (seconds, 0 = none) of a failed Invoke-MgGraphRequest call. The Graph SDK reports a
    # status it does not retry as HttpResponseException (Response = HttpResponseMessage), and a request it gave up
    # retrying as AggregateException around Kiota ApiExceptions (ResponseStatusCode, ResponseHeaders). Property
    # access goes through PSObject.Properties because the module runs with StrictMode 3.
    $info = @{ StatusCode = 0; RetryAfterSeconds = 0 }
    $pending = [System.Collections.Generic.Queue[Exception]]::new()
    if ($Exception) { $pending.Enqueue($Exception) }
    $visited = 0
    while ($pending.Count -gt 0 -and $visited -lt 20) {
        $current = $pending.Dequeue()
        $visited++
        $properties = $current.PSObject.Properties

        if (-not $info.StatusCode) {
            $statusProperty = $properties['ResponseStatusCode']
            if ($statusProperty -and $statusProperty.Value) {
                $info.StatusCode = [int]$statusProperty.Value
            }
            else {
                $responseProperty = $properties['Response']
                if ($responseProperty -and $responseProperty.Value -is [System.Net.Http.HttpResponseMessage]) {
                    $info.StatusCode = [int]$responseProperty.Value.StatusCode
                }
            }
        }

        if (-not $info.RetryAfterSeconds) {
            $rawRetryAfter = $null
            $headersProperty = $properties['ResponseHeaders']
            if ($headersProperty -and $headersProperty.Value) {
                foreach ($headerEntry in $headersProperty.Value.GetEnumerator()) {
                    if ($headerEntry.Key -ieq 'Retry-After') { $rawRetryAfter = @($headerEntry.Value) | Select-Object -First 1 }
                }
            }
            $responseProperty = $properties['Response']
            if (-not $rawRetryAfter -and $responseProperty -and $responseProperty.Value -is [System.Net.Http.HttpResponseMessage]) {
                $retryAfterHeader = $responseProperty.Value.Headers.RetryAfter
                if ($retryAfterHeader -and $null -ne $retryAfterHeader.Delta) { $info.RetryAfterSeconds = $retryAfterHeader.Delta.TotalSeconds }
                elseif ($retryAfterHeader -and $null -ne $retryAfterHeader.Date) { $info.RetryAfterSeconds = ($retryAfterHeader.Date - [DateTimeOffset]::UtcNow).TotalSeconds }
            }
            if ($rawRetryAfter) {
                $parsedSeconds = 0.0
                $parsedDate = [DateTimeOffset]::MinValue
                if ([double]::TryParse([string]$rawRetryAfter, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$parsedSeconds)) {
                    $info.RetryAfterSeconds = $parsedSeconds
                }
                elseif ([DateTimeOffset]::TryParse([string]$rawRetryAfter, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AssumeUniversal, [ref]$parsedDate)) {
                    $info.RetryAfterSeconds = ($parsedDate - [DateTimeOffset]::UtcNow).TotalSeconds
                }
            }
            if ($info.RetryAfterSeconds -lt 0) { $info.RetryAfterSeconds = 0 }
        }

        if ($current -is [AggregateException]) {
            foreach ($innerException in $current.InnerExceptions) { $pending.Enqueue($innerException) }
        }
        elseif ($current.InnerException) {
            $pending.Enqueue($current.InnerException)
        }
    }
    return $info
}

function getRjRbGraphErrorDetail($ErrorRecord) {
    # Code and message of the error JSON that Graph (error.code / error.message) or the Entra token endpoint (error /
    # error_description) sent with a failed request. Sources, in this order: ErrorDetails of the error record (the
    # Graph SDK puts the whole HTTP response there, Invoke-RestMethod the response body) and the messages of the
    # exception chain (a Kiota ApiException carries the body in its message once the SDK gave up retrying).
    # Nothing is read from the network. Returns $null when no such JSON is found (network errors, HTML or text
    # bodies, any other exception). Never throws: it only adds text to an error and must not hide the original one.
    try {
        $candidates = [System.Collections.Generic.List[string]]::new()
        $exception = $null
        if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) {
            if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) { $candidates.Add([string]$ErrorRecord.ErrorDetails.Message) }
            $exception = $ErrorRecord.Exception
        }
        elseif ($ErrorRecord -is [Exception]) {
            $exception = $ErrorRecord
        }
        $pending = [System.Collections.Generic.Queue[Exception]]::new()
        if ($exception) { $pending.Enqueue($exception) }
        $visited = 0
        while ($pending.Count -gt 0 -and $visited -lt 20) {
            $current = $pending.Dequeue()
            $visited++
            if ($current.Message) { $candidates.Add([string]$current.Message) }
            if ($current -is [AggregateException]) {
                foreach ($innerException in $current.InnerExceptions) { $pending.Enqueue($innerException) }
            }
            elseif ($current.InnerException) {
                $pending.Enqueue($current.InnerException)
            }
        }

        foreach ($candidate in $candidates) {
            # Graph error bodies are small; the cap keeps the character scan below short for any odd message
            if ($candidate.Length -gt 16384) { $candidate = $candidate.Substring(0, 16384) }
            $start = $candidate.IndexOf('{')
            $attempts = 0
            while ($start -ge 0 -and $attempts -lt 10) {
                $attempts++
                # End of the JSON object that starts here: braces outside of strings, so text after it does not matter
                $depth = 0; $inString = $false; $escaped = $false; $end = -1
                for ($position = $start; $position -lt $candidate.Length; $position++) {
                    $character = $candidate[$position]
                    if ($inString) {
                        if ($escaped) { $escaped = $false }
                        elseif ($character -eq '\') { $escaped = $true }
                        elseif ($character -eq '"') { $inString = $false }
                    }
                    elseif ($character -eq '"') { $inString = $true }
                    elseif ($character -eq '{') { $depth++ }
                    elseif ($character -eq '}') {
                        $depth--
                        if ($depth -eq 0) { $end = $position; break }
                    }
                }
                if ($end -lt 0) { break }

                $parsed = $null
                try { $parsed = $candidate.Substring($start, $end - $start + 1) | ConvertFrom-Json -ErrorAction Stop } catch { $parsed = $null }
                $errorProperty = if ($parsed -is [System.Management.Automation.PSCustomObject]) { $parsed.PSObject.Properties['error'] } else { $null }
                if ($errorProperty) {
                    $code = $null; $message = $null
                    if ($errorProperty.Value -is [System.Management.Automation.PSCustomObject]) {
                        $codeProperty = $errorProperty.Value.PSObject.Properties['code']
                        $messageProperty = $errorProperty.Value.PSObject.Properties['message']
                        if ($codeProperty -and $codeProperty.Value -is [string]) { $code = $codeProperty.Value }
                        if ($messageProperty -and $messageProperty.Value -is [string]) { $message = $messageProperty.Value }
                    }
                    elseif ($errorProperty.Value -is [string]) {
                        $code = $errorProperty.Value
                        $descriptionProperty = $parsed.PSObject.Properties['error_description']
                        if ($descriptionProperty -and $descriptionProperty.Value -is [string]) { $message = $descriptionProperty.Value }
                    }
                    $code = "$code".Trim()
                    $message = ("$message" -replace '\s+', ' ').Trim()
                    if ($message.Length -gt 500) { $message = $message.Substring(0, 497) + '...' }
                    if ($code -or $message) {
                        $text = if ($code -and $message) { "${code}: $message" } elseif ($code) { $code } else { $message }
                        return [PSCustomObject]@{ Code = $code; Message = $message; Text = $text }
                    }
                }
                $start = $candidate.IndexOf('{', $start + 1)
            }
        }
    }
    catch {
        # The detail is optional; the caller keeps its original error
        $null = $_
    }
    return $null
}

function addRjRbGraphErrorDetail([string]$Text, $Detail) {
    # Appends the error Graph sent (from getRjRbGraphErrorDetail) unless the text already shows it, e.g. because the
    # Graph SDK put the response body into the exception message after giving up its retries
    if (-not $Detail) { return $Text }
    $shownPart = if ($Detail.Message) { $Detail.Message } else { $Detail.Code }
    if ($shownPart -and $Text.Contains($shownPart)) { return $Text }
    return "$Text Graph error: $($Detail.Text)"
}

function Get-RjRbGraphError {
    <#
        .SYNOPSIS
        Reads the HTTP status, the error Graph sent and Retry-After from a failed Microsoft
        Graph call.

        .DESCRIPTION
        A failed Invoke-MgGraphRequest call only says "Response status code does not indicate
        success: Forbidden (Forbidden)."; the reason Graph gave is in the error details. This
        function takes the error record of a catch block and returns the HTTP status, the
        error code and message Graph sent, the Retry-After interval and a text for the error
        message of a runbook.

        The text is the exception message followed by " Graph error: <code>: <message>" when
        Graph sent an error and the exception message does not show it yet, and the exception
        message unchanged otherwise. The returned object converts to this text in a string, so
        "Failed to read the user '$UserName': $(Get-RjRbGraphError $_)" prints it.

        Works for errors of Invoke-MgGraphRequest (also when the Graph SDK gave up after its
        own retries), Invoke-RestMethod and Invoke-RjRbRestMethod*. Only the error JSON of the
        response is used (error.code and error.message, or error and error_description of the
        Entra token endpoint): no response headers, request IDs or request content. The
        message is cut at 500 characters. Nothing is read from the network and the function
        never throws, so it cannot hide the original error; rethrow that one with throw.

        .PARAMETER ErrorRecord
        The error record of the failed call ($_ in a catch block). An exception is accepted
        as well, but for Invoke-MgGraphRequest only the error record carries the error Graph
        sent, so pass $_ rather than $_.Exception.

        .OUTPUTS
        PSCustomObject with StatusCode (HTTP status, 0 when the error is no HTTP response,
        e.g. a network error), Code and Message (the error Graph sent, empty when there was
        none), RetryAfterSeconds (0 when the service sent none) and Text.

        .EXAMPLE
        try {
            $user = Invoke-MgGraphRequest -Uri "https://graph.microsoft.com/v1.0/users/$([uri]::EscapeDataString($UserName))" -Method GET -ErrorAction Stop
        }
        catch {
            $graphError = Get-RjRbGraphError $_
            if ($graphError.StatusCode -eq 404) {
                Write-Error "The user '$UserName' does not exist." -ErrorAction Continue
            }
            else {
                Write-Error "Failed to read the user '$UserName': $graphError" -ErrorAction Continue
            }
            throw
        }
    #>
    param(
        [Parameter(Mandatory = $true, Position = 0, ValueFromPipeline = $true)]
        [AllowNull()]
        [object]$ErrorRecord
    )

    process {
        $statusCode = 0
        $retryAfterSeconds = 0
        $code = ''
        $message = ''
        $text = ''
        try {
            $exception = $null
            if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) { $exception = $ErrorRecord.Exception }
            elseif ($ErrorRecord -is [Exception]) { $exception = $ErrorRecord }

            if ($exception) {
                $text = [string]$exception.Message
                $info = getRjRbGraphErrorInfo $exception
                $statusCode = [int]$info.StatusCode
                $retryAfterSeconds = [int][Math]::Ceiling($info.RetryAfterSeconds)
            }
            elseif ($null -ne $ErrorRecord) {
                $text = [string]$ErrorRecord
            }

            $detail = getRjRbGraphErrorDetail $ErrorRecord
            if ($detail) {
                $code = [string]$detail.Code
                $message = [string]$detail.Message
            }
            $text = (addRjRbGraphErrorDetail $text $detail).Trim()
        }
        catch {
            # Reading the error must never replace it; whatever was read so far is returned
            $null = $_
        }

        $graphError = [PSCustomObject]@{
            StatusCode        = $statusCode
            Code              = $code
            Message           = $message
            RetryAfterSeconds = $retryAfterSeconds
            Text              = $text
        }
        $graphError | Add-Member -MemberType ScriptMethod -Name ToString -Value { $this.Text } -Force
        $graphError
    }
}

function Write-RjRbTerminatingError {
    <#
        .SYNOPSIS
        Writes the reason of an unhandled terminating error to the error stream.

        .DESCRIPTION
        The RealmJoin API returns the job streams to its caller, not the job exception. Because this module sets
        $ErrorActionPreference to Stop, the reason of a throw or of a failed call without try/catch would only be in
        the exception. Call this function in a trap block directly after param() of the runbook; the trap has to stand
        in the runbook, because a module cannot set one for the script that calls it. The 'break' after the call ends
        the job with the original error, so job status and exception do not change.

        The text is the exception message. For a failed Microsoft Graph call the error code and message Graph sent are
        added instead of the whole HTTP response (see Get-RjRbGraphError); for other errors the error details are
        added, cut at 500 characters. Nothing is written when one of the last errors is a Write-Error with the same
        text, so Write-Error "..." -ErrorAction Continue followed by throw "..." shows the reason once.

        The function never throws, so it cannot replace the original error.

        .PARAMETER ErrorRecord
        The error that fired the trap ($_ in the trap block).

        .EXAMPLE
        trap { Write-RjRbTerminatingError $_; break }
    #>
    param(
        [Parameter(Mandatory = $true, Position = 0)]
        [AllowNull()]
        [object]$ErrorRecord
    )

    # Copied first: every error handled below would move the entries of $Error
    $recentErrors = @($Global:Error | Select-Object -First 6)
    $reason = ''
    try {
        $message = ''
        $details = ''
        if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) {
            $message = [string]$ErrorRecord.Exception.Message
            if ($ErrorRecord.ErrorDetails) { $details = ([string]$ErrorRecord.ErrorDetails.Message -replace '\s+', ' ').Trim() }
        }
        elseif ($ErrorRecord -is [Exception]) { $message = [string]$ErrorRecord.Message }

        $graphError = Get-RjRbGraphError $ErrorRecord
        $reason = [string]$graphError.Text
        # Invoke-MgGraphRequest puts the whole HTTP response (request line, headers, body) into the error details:
        # without an error from Graph in it, there is nothing in the dump a caller should read
        $isHttpDump = $details -match '^[A-Z]+ https?://\S+ HTTP/\d'
        if (-not $graphError.Code -and -not $graphError.Message -and $details -and -not $isHttpDump -and -not $reason.Contains($details)) {
            if ($details.Length -gt 500) { $details = $details.Substring(0, 497) + '...' }
            $reason = "$reason $details".Trim()
        }

        # $Error[0] is the error that fired the trap; only the errors before it count as already written. $Error can
        # also hold plain exceptions, which have no Exception property.
        foreach ($recentError in ($recentErrors | Select-Object -Skip 1)) {
            if ($recentError -isnot [System.Management.Automation.ErrorRecord] -or [object]::ReferenceEquals($recentError, $ErrorRecord)) { continue }
            if ($recentError.Exception -isnot [Microsoft.PowerShell.Commands.WriteErrorException]) { continue }
            if ($recentError.Exception.Message -ceq $message -or $recentError.Exception.Message -ceq $reason) { return }
        }
    }
    catch {
        # Reading the error must never replace it; whatever was read so far is written
        $null = $_
    }

    if ([string]::IsNullOrWhiteSpace($reason)) { $reason = 'The runbook ended with an error that has no message.' }
    Write-Error -Message $reason -ErrorAction Continue
}

function Get-RjRbGraphPagedResult {
    <#
        .SYNOPSIS
        Retrieves all items of a paged Microsoft Graph list endpoint by following
        @odata.nextLink.

        .DESCRIPTION
        Calls Invoke-MgGraphRequest for the given URI and for every @odata.nextLink the
        service returns, and returns the items of all pages. The nextLink is used as is.

        Throttled (429) and temporarily unavailable (503, 504) responses are first retried by
        the Graph SDK itself (3 times by default, honoring Retry-After). When the SDK gives up
        on a page, the page is requested again with the same nextLink after the Retry-After
        interval, or after 15, 30, 60 seconds and so on (at most 180) when the service sent
        none, for up to -MaxRetries rounds. Long pulls therefore survive a throttling phase
        instead of losing all pages read so far. A page that still fails, or fails with any
        other status, writes an error naming the failing URI and the error code and message
        Graph sent, and then rethrows the original exception unchanged, so a runbook never
        continues with incomplete data and can still inspect the exception. Progress is logged
        every 5 pages and at the end of a multi-page pull (Write-RjRbLog, verbose stream).

        Replaces the inline Get-GraphPagedResult function that many runbooks carry: same -Uri
        parameter, error handling, progress logging and return value. New are the page-level
        retry and the optional -Headers.

        Requires an active Microsoft.Graph session (Connect-MgGraph); declare the
        Microsoft.Graph.Authentication module in the consuming runbook via #Requires.

        .PARAMETER Uri
        Full URI of the first page, e.g.
        "https://graph.microsoft.com/v1.0/users?`$select=id,userPrincipalName".

        .PARAMETER Headers
        Optional request headers sent with every page, e.g. @{ ConsistencyLevel = 'eventual' }
        for advanced queries with $count, $search or endsWith.

        .PARAMETER MaxRetries
        Page-level retry rounds after the Graph SDK gave up on a throttled (429) or
        temporarily unavailable (503, 504) page. Defaults to 3; 0 fails as soon as the SDK
        gives up, like the inline function.

        .OUTPUTS
        System.Object[]. The items of all pages, as returned by Invoke-MgGraphRequest. Like
        the inline function, the items are written to the pipeline one by one: no item
        returns $null and a single item returns that item, so wrap the call in @() when a
        list is needed.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [string]$Uri,

        [hashtable]$Headers,

        [ValidateRange(0, 10)]
        [int]$MaxRetries = 3
    )

    $allResults = [System.Collections.Generic.List[object]]::new()
    $nextLink = $Uri
    $pageCount = 0
    $retryRound = 0

    do {
        $requestParams = @{ Uri = $nextLink; Method = 'GET'; ErrorAction = 'Stop' }
        if ($Headers) {
            $requestParams.Headers = $Headers
        }

        try {
            $response = Invoke-MgGraphRequest @requestParams
        }
        catch {
            $graphError = getRjRbGraphErrorInfo $_.Exception
            if ($graphError.StatusCode -in @(429, 503, 504) -and $retryRound -lt $MaxRetries) {
                # Same nextLink again: Graph's paging guidance warns against continuing with a token from a retry
                $retryRound++
                $waitSeconds = $graphError.RetryAfterSeconds
                if ($waitSeconds -le 0) {
                    $waitSeconds = [Math]::Min(15 * [Math]::Pow(2, $retryRound - 1), 180)
                }
                $waitSeconds = [int][Math]::Ceiling($waitSeconds)
                Write-RjRbLog -Message "Graph returned $($graphError.StatusCode) for page $($pageCount + 1) after its own retries - retrying in $waitSeconds seconds (round $retryRound of $MaxRetries)" -Verbose
                Start-Sleep -Seconds $waitSeconds
                continue
            }
            # The error line names the URI and the error Graph sent; the original exception is rethrown unchanged,
            # so callers keep its type, status code and ErrorDetails
            $failureText = addRjRbGraphErrorDetail "Failed to retrieve paged data from '$nextLink': $($_.Exception.Message)" (getRjRbGraphErrorDetail $_)
            Write-Error $failureText -ErrorAction Continue
            throw
        }

        $retryRound = 0
        $pageCount++

        # Index access, not dot access: the module runs with Set-StrictMode -Version 3, where a
        # missing key such as '@odata.nextLink' on the last page would throw.
        $pageItems = $null
        $nextLink = $null
        if ($response -is [System.Collections.IDictionary]) {
            $pageItems = $response['value']
            $nextLink = $response['@odata.nextLink']
        }
        elseif ($null -ne $response) {
            $valueProperty = $response.PSObject.Properties['value']
            if ($valueProperty) { $pageItems = $valueProperty.Value }
            $nextLinkProperty = $response.PSObject.Properties['@odata.nextLink']
            if ($nextLinkProperty) { $nextLink = $nextLinkProperty.Value }
        }

        if ($null -ne $pageItems) {
            $allResults.AddRange([object[]]@($pageItems))
        }

        if ($pageCount % 5 -eq 0) {
            Write-RjRbLog -Message "Pagination progress: $pageCount pages, $($allResults.Count) items retrieved so far" -Verbose
        }
    } while ($nextLink)

    if ($pageCount -gt 1) {
        Write-RjRbLog -Message "Pagination complete: $pageCount pages, $($allResults.Count) total items" -Verbose
    }

    return $allResults.ToArray()
}
