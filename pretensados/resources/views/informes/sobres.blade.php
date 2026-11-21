<!doctype html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <title>{{ $inf->titulo }}</title>
    <style>
        @page { size: 220mm 110mm; margin: 0; }
        body { margin: 0; font: 13pt/1.35 Arial, sans-serif; color: #000; }
        .sobre { width: 220mm; height: 110mm; box-sizing: border-box; position: relative; page-break-after: always; }
        .rem { position: absolute; top: 9mm; left: 12mm; font-size: 8.5pt; line-height: 1.3; }
        .rem img { height: 13mm; display: block; margin-bottom: 1mm; }
        .dest { position: absolute; top: 52mm; left: 100mm; width: 110mm; }
        .dest strong { font-size: 14pt; }
        .noprint { padding: 1rem; font: 14px Arial, sans-serif; }
        @media print { .noprint { display: none; } }
    </style>
</head>
<body>
<p class="noprint">{{ $resultado->filas->count() }} sobres · <button onclick="window.print()">Imprimir</button> (elegí tamaño de papel «Sobre DL» o 220 × 110 mm, sin márgenes)</p>
@php($emp = config('empresa'))
@foreach ($resultado->filas as $d)
    <div class="sobre">
        <div class="rem"><img src="{{ asset('img/logo.png') }}" alt=""><strong>{{ $emp['razon_social'] }}</strong><br>{{ $emp['direccion'] }}</div>
        <div class="dest">
            <strong>{{ $d['nombre'] }}</strong><br>
            {{ $d['direccion'] }}<br>
            {{ $d['cp'] ? "({$d['cp']}) " : '' }}{{ $d['localidad'] }}<br>
            {{ $d['provincia'] }}
        </div>
    </div>
@endforeach
</body>
</html>
