# 基准 29 的前置：页面由 28 那份前置脚本负责写，这里直接复用，避免两份 HTML 漂移。
$ErrorActionPreference = 'Stop'
& (Join-Path $PSScriptRoot '28-browser-form.pre.ps1')
