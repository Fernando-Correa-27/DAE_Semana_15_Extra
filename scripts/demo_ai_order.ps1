$ErrorActionPreference = "Stop"
$base = "http://127.0.0.1:8000"

# Wait for the development server to accept connections.
for ($i = 0; $i -lt 60; $i++) {
    try {
        $null = Invoke-RestMethod -Uri "$base/api/products/" -Method Get
        break
    } catch {
        Start-Sleep -Milliseconds 500
    }
}

$products = Invoke-RestMethod -Uri "$base/api/products/" -Method Get
$product = $products | Where-Object { $_.name -eq "Teclado mecánico" } | Select-Object -First 1
if (-not $product) { $product = $products | Select-Object -First 1 }
Write-Output "GET /api/products/ -> id=$($product.id) name=$($product.name) price=$($product.price) stock=$($product.stock)"

$tokenBody = @{ username = "ana"; password = "demo-1234-ficticia" } | ConvertTo-Json
$token = Invoke-RestMethod -Uri "$base/api/token/" -Method Post -ContentType "application/json" -Body $tokenBody
Write-Output "POST /api/token/ -> access token obtained (value omitted)"
$headers = @{ Authorization = "Bearer $($token.access)" }

$orderBody = @{
    items = @(@{ product = $product.id; quantity = 2; price = "0.01" })
    total = "0.02"
} | ConvertTo-Json -Depth 5
Write-Output "POST /api/orders/ request body: $orderBody"
$order = Invoke-RestMethod -Uri "$base/api/orders/" -Method Post -Headers $headers -ContentType "application/json" -Body $orderBody
Write-Output "POST /api/orders/ response: $($order | ConvertTo-Json -Depth 5 -Compress)"

$saved = Invoke-RestMethod -Uri "$base/api/orders/$($order.id)/" -Method Get -Headers $headers
Write-Output "GET /api/orders/$($order.id)/ stored: $($saved | ConvertTo-Json -Depth 5 -Compress)"
