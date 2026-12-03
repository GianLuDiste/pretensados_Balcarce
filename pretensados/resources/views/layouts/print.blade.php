{{-- Layout de impresión (reemplaza los reportes Crystal): Ctrl+P / Guardar como PDF.
     Variables: $titulo, $subtitulo (opcional), $volver (URL al cerrar), $vertical (true = A4 vertical)
     Sección opcional 'acciones': botones extra en la barra (p. ej. Descargar CSV). --}}
<!doctype html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <title>{{ $titulo }}</title>
    <link rel="icon" type="image/png" href="{{ asset('img/favicon.png') }}">
    @include('layouts._print-estilos')
    <style>
        :root { --margen-x: 1.2cm; --margen-y: 1.2cm; }
        body { font:11px/1.35 Arial, sans-serif; color:#000; margin:1.2cm; }
        h2 { font-size:13px; margin:1rem 0 .3rem; }
        table { width:100%; border-collapse:collapse; margin-bottom:.6rem; }
        th, td { border:1px solid #444; padding:2px 5px; vertical-align:top; }
        th { background:#eee; text-align:left; }
        thead { display:table-header-group; }
        tr { page-break-inside:avoid; }
        .r, .num { text-align:right; white-space:nowrap; }
        .nowrap { white-space:nowrap; }
        .info { color:#555; }
        .resumen { display:flex; flex-wrap:wrap; gap:.3rem 1.5rem; margin:.3rem 0 .6rem; }
        .resumen span { color:#555; margin-right:.3rem; }
        tr.grupo th, tr.fila-grupo th { background:#d9dde8; }
        tr.sub td, tr.fila-subtotal td { font-weight:bold; background:#f4f4f4; }
        tr.tot td, tr.fila-total td { font-weight:bold; background:#e6e6e6; }
        .c { text-align:center; }
        tr.grupo th { background:#d9dde8; text-align:left; }
        tr.sub td { font-weight:bold; background:#f4f4f4; }
        tr.tot td, tr.tot th { font-weight:bold; background:#e6e6e6; }
        .muted { color:#555; }
        .barra { height:9px; background:#28324D; }
        @page { size: A4 {{ ($vertical ?? false) ? 'portrait' : 'landscape' }}; }
        @media print { body { margin:0; } }
    </style>
</head>
<body>
<div class="noprint">
    <button class="btn" onclick="window.print()">Imprimir / Guardar PDF</button>
    @yield('acciones')
    @isset($volver)<button class="btn sec" onclick="window.close(); setTimeout(() => location.href = @js($volver), 150)">Cerrar</button>@endisset
</div>
@include('layouts._print-header', ['titulo' => $titulo, 'subtitulo' => $subtitulo ?? ('Fecha: ' . now()->format('d/m/Y'))])
@yield('content')
</body>
</html>
