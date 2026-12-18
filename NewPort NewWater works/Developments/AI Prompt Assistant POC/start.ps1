# Asks for the settings, keeps them only in this window's memory, opens the page and starts the server.
param([switch]$Live)
if ($Live) {
  $env:SCV2_URL = Read-Host 'Tenant address, for example https://my1000000.de1.demo.crm.cloud.sap'
  $env:SCV2_USER = Read-Host 'User name'
  $p = Read-Host 'Password (stays hidden)' -AsSecureString
  $env:SCV2_PASSWORD = [Runtime.InteropServices.Marshal]::PtrToStringBSTR([Runtime.InteropServices.Marshal]::SecureStringToBSTR($p))
}
$k = Read-Host 'Path to the AI Core service key JSON (Enter = no AI)'
if ($k) {
  $env:AICORE_SERVICE_KEY_FILE = $k.Trim('"')
  $rg = Read-Host 'Resource group (Enter = default)'
  if ($rg) { $env:AICORE_RESOURCE_GROUP = $rg }
  $m = Read-Host 'Model name (Enter = gpt-4o-mini)'
  if ($m) { $env:AICORE_MODEL = $m }
}
Start-Process 'http://localhost:8091/'
node server.js
