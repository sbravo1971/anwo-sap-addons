# Define la URL de la API
$url = "http://localhost:8201/api/orders"

# Realiza una solicitud GET a la URL
$response = Invoke-WebRequest -Uri $url -UseBasicParsing

# Verifica el código de estado de la respuesta
if ($response.StatusCode -eq 200) {
    Write-Output "La solicitud fue exitosa."
} else {
    Write-Output "La solicitud falló con el código de estado: $($response.StatusCode)"
}

# Finaliza el script
exit