$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$publicDir = Join-Path $root 'public'
if (-not (Test-Path $publicDir)) { New-Item -ItemType Directory -Path $publicDir | Out-Null }

$index = [System.IO.File]::ReadAllText((Join-Path $root 'Index.html'), [System.Text.Encoding]::UTF8)

# Ganti inline manifest data-URI dengan /manifest.json asli
$manifestPattern = '(?s)<link\s+rel="manifest"\s+href="data:application/manifest\+json,[^"]*">'
$index = [regex]::Replace($index, $manifestPattern, '<link rel="manifest" href="/manifest.json">')

# Sisipkan konfigurasi API GAS, polyfill google.script.run, dan registrasi Service Worker tepat sebelum </head>
$shim = @'
  <script>
    // GANTI URL INI dengan URL Web App Google Apps Script (.../exec) milik kamu
    window.GAS_API_URL = "https://script.google.com/macros/s/AKfycbxnHD8qLVzR_1MX5LA044zSUGhx7E86Borf71Mx6bEfvdhZANqKs-UNjRW2iacHY4zv2A/exec";

    // Polyfill google.script.run -> fetch() ke doPost(e) di form_kpi.js
    if (!window.google || !window.google.script || !window.google.script.run) {
      window.google = window.google || {};
      window.google.script = window.google.script || {};
      function createGasRunner(successCb, failureCb) {
        return new Proxy({}, {
          get: function (_, prop) {
            if (prop === 'withSuccessHandler') {
              return function (fn) { return createGasRunner(fn, failureCb); };
            }
            if (prop === 'withFailureHandler') {
              return function (fn) { return createGasRunner(successCb, fn); };
            }
            return function () {
              var args = Array.prototype.slice.call(arguments);
              if (!window.GAS_API_URL || window.GAS_API_URL.indexOf('GANTI_DENGAN_DEPLOYMENT_ID_KAMU') !== -1) {
                var cfgErr = new Error('GAS_API_URL belum diisi di public/index.html.');
                console.error(cfgErr);
                if (typeof failureCb === 'function') failureCb(cfgErr);
                return;
              }
              fetch(window.GAS_API_URL, {
                method: 'POST',
                headers: { 'Content-Type': 'text/plain;charset=utf-8' },
                body: JSON.stringify({ action: String(prop), args: args })
              })
                .then(function (res) { return res.json(); })
                .then(function (data) {
                  if (data && data.ok) {
                    if (typeof successCb === 'function') successCb(data.result);
                  } else {
                    var apiErr = new Error((data && data.error) ? data.error : 'API GAS mengembalikan error.');
                    if (typeof failureCb === 'function') failureCb(apiErr);
                    else console.error(apiErr);
                  }
                })
                .catch(function (err) {
                  if (typeof failureCb === 'function') failureCb(err);
                  else console.error(err);
                });
            };
          }
        });
      }
      window.google.script.run = createGasRunner(null, null);
    }

    // Registrasi Service Worker untuk PWA & Offline Cache
    if ('serviceWorker' in navigator) {
      window.addEventListener('load', function () {
        navigator.serviceWorker.register('/sw.js').catch(function (err) {
          console.warn('SW gagal terdaftar:', err);
        });
      });
    }
  </script>
</head>
'@

$index = $index.Replace('</head>', $shim)

# Ganti semua <?!= include('nama'); ?> dengan isi file HTML aslinya
$modules = @('dashboard', 'kpi_part', 'quotation_part', 'sppd', 'kpi_service', 'warranty', 'tech_doc')
foreach ($mod in $modules) {
  $modPath = Join-Path $root "$mod.html"
  if (Test-Path $modPath) {
    $modContent = [System.IO.File]::ReadAllText($modPath, [System.Text.Encoding]::UTF8)
    $pattern = "<\?!=\s*include\('$mod'\);\s*\?>"
    $index = [regex]::Replace($index, $pattern, [System.Text.RegularExpressions.MatchEvaluator]{ param($m) $modContent })
  }
}

$outPath = Join-Path $publicDir 'index.html'
[System.IO.File]::WriteAllText($outPath, $index, (New-Object System.Text.UTF8Encoding($false)))
Write-Output ("Built: " + $outPath + " (" + (Get-Item $outPath).Length + " bytes)")
