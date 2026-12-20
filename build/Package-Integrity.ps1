function Write-PackagePublicKey([string]$path, [System.Security.Cryptography.RSA]$key) {
    $public = $key.ExportParameters($false)
    $modulus = [Convert]::ToBase64String($public.Modulus)
    $exponent = [Convert]::ToBase64String($public.Exponent)
    [IO.File]::WriteAllText($path, "$modulus`n$exponent`n", [Text.Encoding]::ASCII)
}

function Write-PackageIntegrity([string]$directory, [System.Security.Cryptography.RSA]$key) {
    # Keep the header and hash order in sync with OutlookPackageTrust.cs.
    $header = [Text.Encoding]::ASCII.GetBytes('OMTSEC01')
    $body = [byte[]]::new($header.Length + 3 * 32)
    $header.CopyTo($body, 0)
    $offset = $header.Length
    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    try {
        foreach ($name in 'OfficeMailTicker.exe', 'OfficeMailTicker.Addin.dll', 'OfficeMailTicker.exe.config') {
            $contents = [IO.File]::OpenRead((Join-Path $directory $name))
            try { $digest = $sha256.ComputeHash($contents) }
            finally { $contents.Dispose() }
            $digest.CopyTo($body, $offset)
            $offset += $digest.Length
        }
    }
    finally { $sha256.Dispose() }

    $signature = $key.SignData($body, [System.Security.Cryptography.HashAlgorithmName]::SHA256,
        [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
    [IO.File]::WriteAllBytes((Join-Path $directory 'OfficeMailTicker.integrity'), [byte[]]($body + $signature))
}
