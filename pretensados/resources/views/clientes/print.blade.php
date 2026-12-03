<!doctype html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <title>Listado de clientes</title>
    <link rel="icon" type="image/png" href="{{ asset('img/favicon.png') }}">
    <style>
        body { font:11px/1.35 Arial, sans-serif; color:#000; margin:1.2cm; }
        h1 { font-size:16px; margin:0 0 .3rem; }
        table { width:100%; border-collapse:collapse; }
        th, td { border:1px solid #444; padding:2px 5px; vertical-align:top; }
        th { background:#eee; text-align:left; }
        thead { display:table-header-group; }
        tr { page-break-inside:avoid; }
        .r { text-align:right; }
        :root { --margen-x: 1.2cm; --margen-y: 1.2cm; }   /* barra de acciones a todo el ancho (css/print.css) */
        @page { size: A4 landscape; }
        @media print { body { margin:0; } }
    </style>
    @include('layouts._print-estilos')
</head>
<body>
<div class="noprint">
    <button class="btn" onclick="window.print()">Imprimir / Guardar PDF</button>
    <a class="btn sec" href="{{ route('clientes.csv', $params) }}">Descargar CSV</a>
    <button class="btn sec" onclick="window.close(); setTimeout(() => location.href = @js(\App\Http\Controllers\ClienteController::urlConsulta()), 150)">Cerrar</button>
</div>
@include('layouts._print-header', ['titulo' => 'LISTADO DE CLIENTES', 'subtitulo' => 'Fecha: ' . now()->format('d/m/Y')])

<p>{{ $clientes->count() }} clientes @if ($filtro) · Filtro: {{ $filtro }} @endif</p>

<table>
    <thead><tr>
        <th class="r">Código</th><th>Razón social</th><th>Dirección</th><th>Localidad</th><th class="r">CP</th>
        <th>Teléfono / Fax</th><th>CUIT</th><th>IVA</th><th>Contacto</th><th>E-mail</th><th>Estado</th>
    </tr></thead>
    <tbody>
    @foreach ($clientes as $c)
        <tr>
            <td class="r">{{ $c->CODIGO }}</td>
            <td>{{ $c->razon_social }}</td>
            <td>{{ $c->DIRECCION }}</td>
            <td>{{ $c->ciudad?->DESCRIPCION }}</td>
            <td class="r">{{ $c->cod_postal ?: '' }}</td>
            <td>{{ trim($c->TELEFONO . ($c->FAX ? ' / ' . $c->FAX : '')) }}</td>
            <td style="white-space:nowrap">{{ $c->CUIT }}</td>
            <td>{{ $c->condicionIva?->DESCRIPCION }}</td>
            <td>{{ $c->CONTACTO }}</td>
            <td>{{ $c->email }}</td>
            <td>{{ \App\Models\Cliente::ESTADOS[$c->estado] ?? $c->estado }}</td>
        </tr>
    @endforeach
    </tbody>
</table>
</body>
</html>
