<#
  Install-Office.ps1
  --------------------------------------------------------------------------
  Compatibilidad: ahora todo el trabajo lo hace Instalar.ps1.
  Se mantiene este nombre para no romper accesos directos o scripts viejos.
  --------------------------------------------------------------------------
#>
& (Join-Path $PSScriptRoot 'Instalar.ps1') @args
exit $LASTEXITCODE
