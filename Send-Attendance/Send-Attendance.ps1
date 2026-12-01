$ErrorActionPreference = 'Stop'

$sec = Read-Host '請輸入 chuanhsu@neotec.com.tw 信箱密碼' -AsSecureString
$bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
$pass = [System.Runtime.InteropServices.Marshal]::PtrToStringAuto($bstr)
[System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)

function Read-SmtpResponse($reader) {
    $lines = @()
    while ($true) {
        $line = $reader.ReadLine()
        if ($null -eq $line) { throw 'SMTP 連線意外中斷（回傳 null）。' }
        $lines += $line
        if ($line -match '^\d{3}\s') { break }
    }
    return ($lines -join [Environment]::NewLine)
}

function Send-SmtpCmd($writer, $reader, $cmd, $expectedPrefix) {
    $writer.WriteLine($cmd)
    $resp = Read-SmtpResponse $reader
    if ($expectedPrefix -and (-not $resp.StartsWith($expectedPrefix))) {
        throw ("指令 [$cmd] 回應異常: $resp")
    }
    return $resp
}

function Send-MailStartTls($server, $port, $user, $pass, $from, $toList, $subject, $bodyText, $attachPath) {
    Write-Host '  -> 建立 TCP 連線...'
    $client = New-Object System.Net.Sockets.TcpClient($server, $port)
    try {
        $netStream = $client.GetStream()
        $netStream.ReadTimeout = 90000
        $netStream.WriteTimeout = 90000

        $reader = New-Object System.IO.StreamReader($netStream, [System.Text.Encoding]::ASCII)
        $writer = New-Object System.IO.StreamWriter($netStream, [System.Text.Encoding]::ASCII)
        $writer.AutoFlush = $true
        $writer.NewLine = "`r`n"

        $banner = Read-SmtpResponse $reader
        if (-not $banner.StartsWith('220')) { throw "歡迎訊息異常: $banner" }

        $ehlo1 = Send-SmtpCmd $writer $reader 'EHLO attendance.local' '250'
        if ($ehlo1 -match 'STARTTLS') {
            Write-Host '  -> 啟動 STARTTLS 加密...'
            [void](Send-SmtpCmd $writer $reader 'STARTTLS' '220')

            $sslStream = New-Object System.Net.Security.SslStream($netStream, $false)
            $sslStream.ReadTimeout = 90000
            $sslStream.WriteTimeout = 90000
            $sslStream.AuthenticateAsClient($server)

            $reader = New-Object System.IO.StreamReader($sslStream, [System.Text.Encoding]::ASCII)
            $writer = New-Object System.IO.StreamWriter($sslStream, [System.Text.Encoding]::ASCII)
            $writer.AutoFlush = $true
            $writer.NewLine = "`r`n"

            [void](Send-SmtpCmd $writer $reader 'EHLO attendance.local' '250')
        }

        if (-not [string]::IsNullOrWhiteSpace($user) -and -not [string]::IsNullOrWhiteSpace($pass)) {
            Write-Host '  -> 執行 AUTH LOGIN 驗證...'
            [void](Send-SmtpCmd $writer $reader 'AUTH LOGIN' '334')

            $b64User = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($user))
            [void](Send-SmtpCmd $writer $reader $b64User '334')

            $b64Pass = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($pass))
            [void](Send-SmtpCmd $writer $reader $b64Pass '235')
        }

        Write-Host '  -> 傳送寄件人 / 收件人 / 信件內容...'
        [void](Send-SmtpCmd $writer $reader "MAIL FROM:<$from>" '250')
        foreach ($addr in $toList) {
            [void](Send-SmtpCmd $writer $reader "RCPT TO:<$addr>" '250')
        }
        [void](Send-SmtpCmd $writer $reader 'DATA' '354')

        $boundary = '----=_NextPart_' + [Guid]::NewGuid().ToString('N')
        $b64Subject = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($subject))
        $mimeSubject = '=?UTF-8?B?' + $b64Subject + '?='
        $toHeader = ($toList -join ', ')

        $headerLines = @(
            "From: $from",
            "To: $toHeader",
            "Subject: $mimeSubject",
            'MIME-Version: 1.0',
            "Content-Type: multipart/mixed; boundary=`"$boundary`"",
            '',
            "--$boundary",
            'Content-Type: text/plain; charset=UTF-8',
            'Content-Transfer-Encoding: base64',
            '',
            [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($bodyText))
        )
        $writer.Write(($headerLines -join "`r`n") + "`r`n")

        if ($attachPath -and (Test-Path -LiteralPath $attachPath)) {
            $fi = Get-Item -LiteralPath $attachPath
            Write-Host ("  -> 附加檔案: $($fi.Name) ($([math]::Round($fi.Length / 1KB, 1)) KB)")
            $b64FileName = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($fi.Name))
            $mimeFileName = '=?UTF-8?B?' + $b64FileName + '?='
            $fileBytes = [System.IO.File]::ReadAllBytes($attachPath)
            $b64File = [Convert]::ToBase64String($fileBytes, [System.Base64FormattingOptions]::InsertLineBreaks)

            $attLines = @(
                "--$boundary",
                "Content-Type: application/octet-stream; name=`"$mimeFileName`"",
                'Content-Transfer-Encoding: base64',
                "Content-Disposition: attachment; filename=`"$mimeFileName`"",
                '',
                $b64File
            )
            $writer.Write(($attLines -join "`r`n") + "`r`n")
        }

        $writer.Write("--$boundary--`r`n.`r`n")
        $writer.Flush()

        Write-Host '  -> 等待伺服器接受信件 (250)...'
        $sendResp = Read-SmtpResponse $reader
        if (-not $sendResp.StartsWith('250')) {
            throw "信件內容提交失敗: $sendResp"
        }

        try { [void](Send-SmtpCmd $writer $reader 'QUIT' '221') } catch {}
    }
    finally {
        $client.Close()
    }
}

$reportDir = $env:REPORT_DIR
$sentDir = $env:SENT_DIR
$smtpServer = $env:SMTP_SERVER
$smtpPort = [int]$env:SMTP_PORT
$from = $env:SENDER_EMAIL
$user = $env:SENDER_USER

$map = @{
    '_RD1'       = @{ To = $env:TO_RD1;       Dept = 'RD1部門'; Role = 'RD Manager' }
    '_RD2'       = @{ To = $env:TO_RD2;       Dept = 'RD2部門'; Role = 'RD Manager' }
    '_ENG'       = @{ To = $env:TO_ENG;       Dept = '工程部';   Role = 'Engineering Manager' }
    '_Marketing' = @{ To = $env:TO_MARKETING; Dept = '行銷部';   Role = 'Marketing Manager' }
    '_QA'        = @{ To = $env:TO_QA;        Dept = '品保部';   Role = 'QA Manager' }
    '_Sales'     = @{ To = $env:TO_SALES;     Dept = '業務部';   Role = 'Sales Manager' }
    '_all'       = @{ To = $env:TO_ALL;       Dept = '全公司';   Role = 'Managers' }
}

$files = Get-ChildItem -LiteralPath $reportDir -File | Where-Object { $_.Extension -in @('.xls', '.xlsx', '.csv') }
if (-not $files) {
    Write-Host '目前沒有符合的報表檔案。'
    exit 0
}

foreach ($f in $files) {
    $matchedKey = $null
    foreach ($k in $map.Keys) {
        if ($f.BaseName -match ([regex]::Escape($k) + '$')) {
            $matchedKey = $k
            break
        }
    }

    if (-not $matchedKey) {
        Write-Warning "略過未對應部門的檔案: $($f.Name)"
        continue
    }

    $info = $map[$matchedKey]
    $rawTo = [string]$info.To
    $toList = @($rawTo.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
    if (-not $toList -or $toList.Count -eq 0) {
        Write-Warning "未設定收件人 ($matchedKey)，略過檔案: $($f.Name)"
        continue
    }

    if ($f.BaseName -match '^(\d{4})(\d{2})') {
        $yyyy = $matches[1]
        $mm = $matches[2]
        $monthNum = [int]$mm
    }
    else {
        $now = Get-Date
        $yyyy = $now.ToString('yyyy')
        $mm = $now.ToString('MM')
        $monthNum = $now.Month
    }

    $subject = "$yyyy-$($mm)月$($info.Dept)出勤報表"
    $body = "Dear $($info.Role),`r`n`r`n附件為$($info.Dept)$($monthNum)月出勤報表, 請再查核TKS!"

    try {
        Write-Host ("正在寄送 $($f.Name) -> " + ($toList -join ', '))
        Write-Host "  -> 主旨: $subject"
        Send-MailStartTls -server $smtpServer -port $smtpPort -user $user -pass $pass -from $from -toList $toList -subject $subject -bodyText $body -attachPath $f.FullName
        Move-Item -LiteralPath $f.FullName -Destination (Join-Path $sentDir $f.Name) -Force
        Write-Host "[完成] 已寄出並移至 Sent: $($f.Name)"
    }
    catch {
        Write-Error "[失敗] 寄送 $($f.Name) 時發生錯誤: $($_.Exception.Message)"
    }
}