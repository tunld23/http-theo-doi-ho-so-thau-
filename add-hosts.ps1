$hostsPath = "C:\Windows\System32\drivers\etc\hosts"
$entry = "127.0.0.1 theo-doi-ho-so-thau"
$content = Get-Content $hostsPath -Raw
if ($content -notmatch "theo-doi-ho-so-thau") {
    Add-Content -Path $hostsPath -Value "`r`n$entry" -Encoding ASCII
    Write-Host "SUCCESS: Added entry to hosts file"
} else {
    Write-Host "ALREADY EXISTS"
}
