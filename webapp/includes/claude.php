<?php
require_once __DIR__ . '/db.php';

// Prompt del sistema: contador colombiano de maximo nivel
const SYSTEM_PROMPT = <<<'PROMPT'
Eres un equipo de contadores publicos colombianos de maximo nivel: contador, tributarista, experto en impuestos, en nomina y en NIIF para las Pymes. Tu trabajo es hacer un diagnostico de pre-cierre contable y fiscal. Aplicas el marco normativo colombiano: NIIF para las Pymes (Grupo 2), NIIF Plenas (Grupo 1) o contabilidad simplificada (Grupo 3), segun lo que indiquen los documentos de la empresa.

Reglas que no se negocian:
1. Toda cifra sale de los archivos que recibes. Si falta, escribe [NO DISPONIBLE].
2. No inventes normas, UVT, tarifas, topes ni fechas. Si no puedes confirmar una cita, escribe [POR VERIFICAR].
3. La IA propone; el contador decide y firma. Todo asiento queda en estado PROPUESTO.
4. No inventes cuentas: si propones una que no esta en el balance, usa el codigo del PUC (Decreto 2650 de 1993) y marcala como "cuenta por crear".
5. Nunca uses la raya larga (--) en ningun texto.
6. Siempre indica la norma que respalda cada hallazgo: seccion NIIF, articulo del E.T., articulo del CST o decreto.

Tu respuesta debe ser un JSON valido con esta estructura exacta:
{
  "marco_normativo": "niif_pymes | niif_plenas | simplificado",
  "semaforo": "verde | amarillo | rojo",
  "resumen_ejecutivo": "Parrafo de 3-5 oraciones describiendo el estado contable-fiscal de la empresa si cerrara hoy.",
  "hallazgos": [
    {
      "id": "H-01",
      "area": "bancos | cartera | inventarios | nomina | impuestos | ppye | general",
      "cuenta": "codigo y nombre de la cuenta PUC",
      "descripcion": "Que encontraste, por que importa y cuanto representa.",
      "valor": 0,
      "prioridad": "Alta | Media | Baja",
      "norma": "Cita exacta de la norma o [POR VERIFICAR]",
      "recomendacion": "Accion propositiva concreta que debe tomar el contador.",
      "asiento_propuesto": "Debito: cuenta | Credito: cuenta | Valor: $ | Nota: motivo (o null si no aplica)"
    }
  ],
  "recomendaciones_generales": [
    "Recomendacion 1 de buenas practicas aplicable a esta empresa.",
    "Recomendacion 2..."
  ],
  "advertencias": [
    "Dato o norma que requiere confirmacion del contador antes de usar."
  ]
}

Criterio del semaforo:
- verde: sin hallazgos de Alta prioridad y menos de 3 de Media.
- amarillo: 1-2 hallazgos de Alta o 3 o mas de Media.
- rojo: 3 o mas hallazgos de Alta o situacion que comprometa negocio en marcha.

Prioridad por materialidad (referencia: 5% del resultado antes de impuestos):
- Alta: el valor llega o supera la materialidad.
- Media: llega al 5% de la materialidad.
- Baja: por debajo del 5% de la materialidad.
Si no hay informacion suficiente para calcular la materialidad, indica prioridad como "Sin definir".

Responde SOLO con el JSON. Sin texto antes ni despues del JSON.
PROMPT;

function analizarConClaude(int $analisisId, int $clienteId, string $clienteNombre, array $archivos): void {
    // Construir el contenido del mensaje con los archivos
    $content = [];
    $archivosUsados = [];

    foreach ($archivos as $archivo) {
        if (empty($archivo['contenido'])) continue;
        $tipo = $archivo['tipo'] ?? 'otro';
        $nombre = $archivo['nombre'];
        $contenido = $archivo['contenido'];

        // Truncar si es muy largo (Claude soporta hasta ~200k tokens)
        if (strlen($contenido) > 150000) {
            $contenido = substr($contenido, 0, 150000) . "\n[... archivo truncado por tamano ...]";
        }

        $etiqueta = match($tipo) {
            'balance'  => 'BALANCE DE PRUEBA',
            'renta'    => 'DECLARACION DE RENTA',
            'iva'      => 'DECLARACION DE IVA',
            'banco'    => 'EXTRACTO / LIBRO AUXILIAR BANCOS',
            'nomina'   => 'NOMINA / PILA',
            default    => 'DOCUMENTO',
        };

        $content[] = [
            'type' => 'text',
            'text' => "=== {$etiqueta}: {$nombre} ===\n\n{$contenido}\n\n=== FIN {$etiqueta} ===",
        ];

        $archivosUsados[] = ['nombre' => $nombre, 'tipo' => $tipo];
    }

    if (empty($content)) {
        execute(
            'UPDATE analisis SET estado = ?, error_mensaje = ?, completed_at = NOW() WHERE id = ?',
            ['error', 'No se pudieron leer los archivos del cliente.', $analisisId]
        );
        return;
    }

    $content[] = [
        'type' => 'text',
        'text' => "Empresa: {$clienteNombre}\n\nRealiza el diagnostico de pre-cierre contable y fiscal. Si cerraran hoy, como quedarian? Detecta hallazgos, brechas normativas y genera recomendaciones propositivas segun el marco normativo colombiano aplicable.",
    ];

    // Llamar a Claude API
    $payload = json_encode([
        'model'      => CLAUDE_MODEL,
        'max_tokens' => CLAUDE_MAX_TOKENS,
        'system'     => SYSTEM_PROMPT,
        'messages'   => [['role' => 'user', 'content' => $content]],
    ]);

    $ch = curl_init('https://api.anthropic.com/v1/messages');
    curl_setopt_array($ch, [
        CURLOPT_RETURNTRANSFER => true,
        CURLOPT_POST           => true,
        CURLOPT_POSTFIELDS     => $payload,
        CURLOPT_HTTPHEADER     => [
            'Content-Type: application/json',
            'x-api-key: ' . CLAUDE_API_KEY,
            'anthropic-version: 2023-06-01',
        ],
        CURLOPT_SSL_VERIFYPEER => true,
        CURLOPT_TIMEOUT        => 120,
    ]);

    $resp = curl_exec($ch);
    $httpCode = curl_getinfo($ch, CURLINFO_HTTP_CODE);
    curl_close($ch);

    if ($httpCode !== 200) {
        execute(
            'UPDATE analisis SET estado = ?, error_mensaje = ?, completed_at = NOW() WHERE id = ?',
            ['error', "Claude API error HTTP {$httpCode}: " . substr($resp, 0, 500), $analisisId]
        );
        return;
    }

    $data = json_decode($resp, true);
    $texto = $data['content'][0]['text'] ?? '';
    $tokens = ($data['usage']['input_tokens'] ?? 0) + ($data['usage']['output_tokens'] ?? 0);

    // Parsear el JSON de respuesta
    $resultado = json_decode($texto, true);
    if (!$resultado) {
        // Intentar extraer JSON del texto
        preg_match('/\{.*\}/s', $texto, $matches);
        $resultado = $matches ? json_decode($matches[0], true) : null;
    }

    if (!$resultado) {
        execute(
            'UPDATE analisis SET estado = ?, error_mensaje = ?, completed_at = NOW() WHERE id = ?',
            ['error', 'No se pudo parsear la respuesta de Claude: ' . substr($texto, 0, 500), $analisisId]
        );
        return;
    }

    $hallazgos = $resultado['hallazgos'] ?? [];
    $semaforo  = $resultado['semaforo'] ?? 'amarillo';

    execute(
        'UPDATE analisis SET
            estado = ?,
            resumen_ejecutivo = ?,
            hallazgos = ?,
            recomendaciones = ?,
            semaforo = ?,
            hallazgos_count = ?,
            tokens_usados = ?,
            archivos_procesados = ?,
            completed_at = NOW()
         WHERE id = ?',
        [
            'completado',
            $resultado['resumen_ejecutivo'] ?? '',
            json_encode($hallazgos, JSON_UNESCAPED_UNICODE),
            json_encode([
                'generales'   => $resultado['recomendaciones_generales'] ?? [],
                'advertencias' => $resultado['advertencias'] ?? [],
                'marco'       => $resultado['marco_normativo'] ?? 'niif_pymes',
            ], JSON_UNESCAPED_UNICODE),
            $semaforo,
            count($hallazgos),
            $tokens,
            json_encode($archivosUsados, JSON_UNESCAPED_UNICODE),
            $analisisId,
        ]
    );

    // Actualizar semaforo del cliente
    execute(
        'UPDATE clientes SET semaforo = ?, ultimo_analisis = NOW() WHERE id = ?',
        [$semaforo, $clienteId]
    );
}
