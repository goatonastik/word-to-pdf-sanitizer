param()
$ErrorActionPreference='Stop'
try {
    $options=[Console]::In.ReadToEnd()|ConvertFrom-Json
    $limit=[int]$options.limit; $seconds=[int]$options.timeout
    if($limit -lt 1-or $limit -gt 16777216-or $seconds -lt 1-or $seconds -gt 30){throw 'Invalid download bounds.'}
    $uri=[Uri]$options.url
    [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12
    for($hop=0;$hop -le 5;$hop++) {
        if($uri.Scheme -ne 'https'){throw 'Release downloads require HTTPS.'}
        $request=[Net.HttpWebRequest]::Create($uri)
        $request.UserAgent='WordPdfSanitizer-Updater';$request.AllowAutoRedirect=$false
        $request.Timeout=$seconds*1000;$request.ReadWriteTimeout=$seconds*1000
        $response=$request.GetResponse()
        try {
            $code=[int]$response.StatusCode
            if($code -ge 300-and $code -lt 400){
                if($hop -eq 5-or !$response.Headers['Location']){throw 'Invalid release redirect.'}
                $uri=[Uri]::new($uri,$response.Headers['Location']);continue
            }
            if($response.ContentLength -gt $limit){throw 'Release response exceeds its size limit.'}
            $stream=$response.GetResponseStream();$output=[Console]::OpenStandardOutput()
            try {
                $buffer=New-Object byte[] 65536;$received=0
                while(($count=$stream.Read($buffer,0,$buffer.Length)) -gt 0){
                    $received+=$count;if($received -gt $limit){throw 'Release response exceeds its size limit.'}
                    $output.Write($buffer,0,$count)
                }
                $output.Flush()
            } finally {$stream.Dispose()}
            exit 0
        } finally {$response.Dispose()}
    }
} catch {[Console]::Error.WriteLine($_.Exception.Message);exit 1}
