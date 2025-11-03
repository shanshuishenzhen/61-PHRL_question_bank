# 测试AB表对比文件上传
$uri = "http://127.0.0.1:5000/duplicate/compare-upload"
$fileA = "uploads\test_table_a.xlsx"
$fileB = "uploads\test_table_b.xlsx"

# 检查文件是否存在
if (-not (Test-Path $fileA)) {
    Write-Host "文件A不存在: $fileA"
    exit 1
}

if (-not (Test-Path $fileB)) {
    Write-Host "文件B不存在: $fileB"
    exit 1
}

# 创建multipart/form-data请求
$boundary = [System.Guid]::NewGuid().ToString()
$LF = "`r`n"

$bodyLines = (
    "--$boundary",
    "Content-Disposition: form-data; name=`"file_a`"; filename=`"test_table_a.xlsx`"",
    "Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet$LF",
    [System.IO.File]::ReadAllBytes($fileA),
    "--$boundary",
    "Content-Disposition: form-data; name=`"file_b`"; filename=`"test_table_b.xlsx`"",
    "Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet$LF",
    [System.IO.File]::ReadAllBytes($fileB),
    "--$boundary--$LF"
) -join $LF

try {
    $response = Invoke-WebRequest -Uri $uri -Method POST -ContentType "multipart/form-data; boundary=$boundary" -Body $bodyLines -UseBasicParsing
    Write-Host "响应状态: $($response.StatusCode)"
    Write-Host "响应内容: $($response.Content)"
} catch {
    Write-Host "请求失败: $($_.Exception.Message)"
    if ($_.Exception.Response) {
        Write-Host "状态码: $($_.Exception.Response.StatusCode)"
        Write-Host "响应内容: $($_.Exception.Response | Get-Member)"
    }
}