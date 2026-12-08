<?php
require_once __DIR__ . '/db.php';

// --- Tokens OAuth ---

function driveGetAccessToken(): ?string {
    $refreshToken = getConfig('google_refresh_token');
    if (!$refreshToken) return null;

    $cached    = getConfig('google_access_token');
    $expiry    = (int) getConfig('google_token_expiry');
    if ($cached && time() < $expiry - 60) return $cached;

    // Refrescar token
    $resp = httpPost('https://oauth2.googleapis.com/token', [
        'client_id'     => GOOGLE_CLIENT_ID,
        'client_secret' => GOOGLE_CLIENT_SECRET,
        'refresh_token' => $refreshToken,
        'grant_type'    => 'refresh_token',
    ]);
    $data = json_decode($resp, true);
    if (empty($data['access_token'])) return null;

    setConfig('google_access_token', $data['access_token']);
    setConfig('google_token_expiry', (string)(time() + ($data['expires_in'] ?? 3600)));
    return $data['access_token'];
}

function driveIsConnected(): bool {
    return !empty(getConfig('google_refresh_token'));
}

function driveGetAuthUrl(): string {
    $params = http_build_query([
        'client_id'     => GOOGLE_CLIENT_ID,
        'redirect_uri'  => GOOGLE_REDIRECT_URI,
        'response_type' => 'code',
        'scope'         => 'https://www.googleapis.com/auth/drive.readonly',
        'access_type'   => 'offline',
        'prompt'        => 'consent',
    ]);
    return 'https://accounts.google.com/o/oauth2/v2/auth?' . $params;
}

function driveExchangeCode(string $code): bool {
    $resp = httpPost('https://oauth2.googleapis.com/token', [
        'client_id'     => GOOGLE_CLIENT_ID,
        'client_secret' => GOOGLE_CLIENT_SECRET,
        'code'          => $code,
        'redirect_uri'  => GOOGLE_REDIRECT_URI,
        'grant_type'    => 'authorization_code',
    ]);
    $data = json_decode($resp, true);
    if (empty($data['refresh_token'])) return false;

    setConfig('google_refresh_token', $data['refresh_token']);
    setConfig('google_access_token', $data['access_token'] ?? '');
    setConfig('google_token_expiry', (string)(time() + ($data['expires_in'] ?? 3600)));
    return true;
}

// --- Listar carpetas (clientes) ---

function driveListarCarpetasCliente(): array {
    $token = driveGetAccessToken();
    if (!$token) return [];

    // Busca carpetas en unidades compartidas
    $params = http_build_query([
        'q'                       => "mimeType='application/vnd.google-apps.folder' and trashed=false",
        'fields'                  => 'files(id,name,parents)',
        'supportsAllDrives'       => 'true',
        'includeItemsFromAllDrives' => 'true',
        'pageSize'                => 100,
        'orderBy'                 => 'name',
    ]);
    $resp = httpGet("https://www.googleapis.com/drive/v3/files?{$params}", $token);
    $data = json_decode($resp, true);
    return $data['files'] ?? [];
}

// --- Listar archivos dentro de una carpeta ---

function driveListarArchivos(string $folderId): array {
    $token = driveGetAccessToken();
    if (!$token) return [];

    $params = http_build_query([
        'q'                         => "'{$folderId}' in parents and trashed=false",
        'fields'                    => 'files(id,name,mimeType,size,modifiedTime)',
        'supportsAllDrives'         => 'true',
        'includeItemsFromAllDrives' => 'true',
        'pageSize'                  => 200,
        'orderBy'                   => 'modifiedTime desc',
    ]);
    $resp = httpGet("https://www.googleapis.com/drive/v3/files?{$params}", $token);
    $data = json_decode($resp, true);
    return $data['files'] ?? [];
}

// --- Descargar contenido de un archivo ---

function driveDescargarArchivo(string $fileId, string $mimeType): ?string {
    $token = driveGetAccessToken();
    if (!$token) return null;

    // Google Sheets: exportar como CSV
    if ($mimeType === 'application/vnd.google-apps.spreadsheet') {
        $params = http_build_query(['mimeType' => 'text/csv']);
        return httpGet("https://www.googleapis.com/drive/v3/files/{$fileId}/export?{$params}", $token);
    }

    // Excel / CSV / PDF: descargar directo
    $params = http_build_query(['alt' => 'media', 'supportsAllDrives' => 'true']);
    return httpGet("https://www.googleapis.com/drive/v3/files/{$fileId}?{$params}", $token);
}

// --- Detectar tipo de documento contable ---

function clasificarArchivo(array $file): string {
    $nombre = strtolower($file['name']);
    if (strpos($nombre, 'balance') !== false || strpos($nombre, 'prueba') !== false) return 'balance';
    if (strpos($nombre, 'renta') !== false || strpos($nombre, '110') !== false) return 'renta';
    if (strpos($nombre, 'iva') !== false || strpos($nombre, '300') !== false) return 'iva';
    if (strpos($nombre, 'banco') !== false || strpos($nombre, 'extracto') !== false) return 'banco';
    if (strpos($nombre, 'nomina') !== false || strpos($nombre, 'pila') !== false) return 'nomina';
    return 'otro';
}

// --- HTTP helpers ---

function httpGet(string $url, ?string $token = null): string {
    $headers = ['Accept: application/json'];
    if ($token) $headers[] = "Authorization: Bearer {$token}";
    $ch = curl_init($url);
    curl_setopt_array($ch, [
        CURLOPT_RETURNTRANSFER => true,
        CURLOPT_HTTPHEADER     => $headers,
        CURLOPT_SSL_VERIFYPEER => true,
        CURLOPT_TIMEOUT        => 30,
    ]);
    $resp = curl_exec($ch);
    curl_close($ch);
    return $resp ?: '';
}

function httpPost(string $url, array $data): string {
    $ch = curl_init($url);
    curl_setopt_array($ch, [
        CURLOPT_RETURNTRANSFER => true,
        CURLOPT_POST           => true,
        CURLOPT_POSTFIELDS     => http_build_query($data),
        CURLOPT_HTTPHEADER     => ['Content-Type: application/x-www-form-urlencoded'],
        CURLOPT_SSL_VERIFYPEER => true,
        CURLOPT_TIMEOUT        => 30,
    ]);
    $resp = curl_exec($ch);
    curl_close($ch);
    return $resp ?: '';
}
