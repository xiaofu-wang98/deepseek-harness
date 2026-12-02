param([switch]$Headless,[string]$Task,[int]$Port=3081,[string]$Config='config/company.json',[string]$Model,[ValidateSet('custom','deepseek-official')][string]$Provider,[switch]$BuildOnly)
$ErrorActionPreference='Stop'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$OutputEncoding = [Console]::OutputEncoding
$root=Split-Path -Parent $PSScriptRoot
Set-Location $root
$env:DSH_HOME=Join-Path $root '.dsh-review-home'
$bootstrapDir=Join-Path $env:DSH_HOME 'bootstrap'
New-Item -ItemType Directory -Force -Path $bootstrapDir | Out-Null

function Install-FirstRunDependencies {
 $nodeFingerprint=(Get-FileHash -Algorithm SHA256 -LiteralPath (Join-Path $root 'package-lock.json')).Hash.ToLowerInvariant()
 $pythonFingerprint=(Get-FileHash -Algorithm SHA256 -LiteralPath (Join-Path $root 'requirements.txt')).Hash.ToLowerInvariant()
 $nodeStamp=Join-Path $bootstrapDir "node-$nodeFingerprint.ok"
 $pythonStamp=Join-Path $bootstrapDir "python-$pythonFingerprint.ok"
 try {
  if(-not (Test-Path -LiteralPath $nodeStamp)){
   if(-not (Get-Command npm.cmd -ErrorAction SilentlyContinue)){throw '未找到 npm.cmd，请先安装 Node.js。'}
   Write-Host '[ADQC] 首次启动：正在执行 npm ci ...' -ForegroundColor Cyan
   & npm.cmd ci --no-audit --no-fund
   if($LASTEXITCODE -ne 0){throw "npm ci 失败，退出代码 $LASTEXITCODE。"}
   New-Item -ItemType File -Force -Path $nodeStamp | Out-Null
  }
  if(-not (Test-Path -LiteralPath $pythonStamp)){
   if(-not (Get-Command python.exe -ErrorAction SilentlyContinue)){throw '未找到 python.exe，请先安装 Python 3。'}
   Write-Host '[ADQC] 首次启动：正在安装 Python requirements ...' -ForegroundColor Cyan
   & python -m pip install -r requirements.txt
   if($LASTEXITCODE -ne 0){throw "Python requirements 安装失败，退出代码 $LASTEXITCODE。"}
   New-Item -ItemType File -Force -Path $pythonStamp | Out-Null
  }
 } catch {
  $message=$_.Exception.Message
  throw @"
首次依赖安装未完成：$message

请检查公司网络、npm/Python 安装与代理设置，然后在本目录手动执行：
  npm ci
  python -m pip install -r requirements.txt

修复后重新双击 START.cmd。已存在的配置和审核输出不会被删除。
"@
 }
}

Install-FirstRunDependencies
$hasCompanyConfig=Test-Path -LiteralPath $Config -PathType Leaf
if(-not $hasCompanyConfig -and $Config -ne 'config/company.json'){throw "找不到指定配置文件：$Config"}
$settingsPath=if($hasCompanyConfig){$Config}else{'config/company.example.json'}
$settings=Get-Content -LiteralPath $settingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
$companyKey=if($env:CDMO_LLM_API_KEY){$env:CDMO_LLM_API_KEY}else{$settings.api_key}
$companyEnabled=$hasCompanyConfig -and $companyKey -and $companyKey -ne 'REPLACE_WITH_COMPANY_API_KEY'
if($companyEnabled){$env:CDMO_LLM_API_KEY=$companyKey}
if(-not $Provider){$Provider=if($companyEnabled){'custom'}else{'deepseek-official'}}
if($Provider -eq 'custom' -and -not $companyEnabled){throw '请在 config/company.json 配置公司网关 API Key，或选择 DeepSeek 官方直连。'}
$env:CDMO_MAX_OUTPUT_TOKENS=[string]$settings.max_output_tokens
$env:CDMO_CONTEXT_WINDOW=[string]$settings.context_window
$inlineBytes=$(if($null -ne $settings.tool_result_inline_bytes){[int]$settings.tool_result_inline_bytes}else{196608})
if($inlineBytes -lt 50000){throw 'tool_result_inline_bytes must be at least 50000'}
$env:CDMO_TOOL_RESULT_INLINE_BYTES=[string]$inlineBytes
$env:CDMO_REVIEW_SECONDS=[string]$settings.review_seconds
$env:CDMO_REVIEW_CALLS=[string]$settings.review_calls
$env:CDMO_CONTINUOUS_SECONDS=[string]$(if($null -ne $settings.review_continuous_seconds){$settings.review_continuous_seconds}else{1200})
$env:CDMO_STALL_CALLS=[string]$(if($null -ne $settings.review_stall_calls){$settings.review_stall_calls}else{120})
$calculationMode=$(if($null -ne $settings.calculation_scanner_mode){[string]$settings.calculation_scanner_mode}else{'candidate'})
if($calculationMode -notin @('off','shadow','candidate')){throw 'calculation_scanner_mode must be off, shadow or candidate'}
$env:CDMO_CALC_SCANNER_MODE=$calculationMode
$officialModels=@('deepseek-flash','deepseek-v4-pro','deepseek-v4-flash')
if($Provider -eq 'deepseek-official'){
 if(-not $Model){$Model='deepseek-flash'}
 if($Model -notin $officialModels){throw 'DeepSeek 官方模型支持 deepseek-flash 和 deepseek-v4-pro。'}
}else{
 if(-not $Model){$Model=$settings.default_model}
 if($Model -notin $settings.models){throw 'Model not in configured models'}
}
if($companyEnabled -and $settings.api -notin @('openai-responses','openai-completions')){throw 'Unsupported API protocol'}
$env:PYTHONUTF8='1'
New-Item -ItemType Directory -Force -Path "$env:DSH_HOME/.agent-presets/cdmo-review" | Out-Null
$preset=Get-Content config/presets/cdmo-review/agent.cordis.yml -Raw -Encoding UTF8
$rulePrompt=& python src/cdmo_review/rule_config.py --prompt
if($LASTEXITCODE -ne 0){throw '规则配置校验失败；请修正config/review-rules.json后再启动。'}
$ruleScope='以下规则目录仅用于当前 review_task 明确包含的范围；跨来源固定任务不得据此扩展为报告全面自审。'
$persona=((Get-Content config/presets/cdmo-review/instructions.txt -Raw -Encoding UTF8)+"`n"+$ruleScope+"`n"+($rulePrompt -join "`n")).Replace("'","''").Replace("`r",'').Replace("`n",' ')
$ext=([Uri](Join-Path $root 'extensions/cdmo-review/index.mjs')).AbsoluteUri.Replace("'","''")
$uploadExt=([Uri](Join-Path $root 'extensions/adqc-upload/index.mjs')).AbsoluteUri.Replace("'","''")
[IO.File]::WriteAllText("$env:DSH_HOME/.agent-presets/cdmo-review/agent.cordis.yml",$preset.Replace('__CDMO_EXTENSION__',$ext).Replace('__CDMO_PERSONA__',$persona),(New-Object System.Text.UTF8Encoding($false)))
Copy-Item config/presets/cdmo-review/preset.yml "$env:DSH_HOME/.agent-presets/cdmo-review/preset.yml" -Force
$model=$Model.Replace("'","''")
$patch=@"
- id: agent-default-model
  name: '@deepseek-ai/dsh-agent-default-model'
  config:
    provider: $Provider
    model: '$model'
- id: llm-deepseek
  name: '@deepseek-ai/dsh-llm-deepseek'
  config:
    baseURL: 'https://api.deepseek.com'
    apiKeyEnv: DEEPSEEK_API_KEY
    maxTokens: $($settings.max_output_tokens)
    models:
      - id: deepseek-flash
        name: 'DeepSeek Flash'
        contextWindow: 1000000
        inputModalities: [text, image]
      - id: deepseek-v4-pro
        name: 'DeepSeek V4 Pro'
        contextWindow: 1000000
      - id: deepseek-v4-flash
        name: 'DeepSeek Flash（兼容旧会话）'
        contextWindow: 1000000
"@
if($companyEnabled){
 $url=$settings.base_url.Replace("'","''")
 $effort=$settings.reasoning_effort
 if($effort -notin @('off','low','medium','high','xhigh')){throw 'Invalid reasoning effort'}
 $patch += @"

- id: llm-pi-ai
  name: '@deepseek-ai/dsh-llm-pi-ai'
  config:
    providers:
      custom:
        defaultContextWindow: $($settings.context_window)
        defaultMaxTokens: $($settings.max_output_tokens)
        apiKeyEnv: CDMO_LLM_API_KEY
        api: $($settings.api)
        baseURL: '$url'
        reasoning: '$effort'
        timeoutMs: $($settings.request_timeout_ms)
        streamIdleTimeoutMs: $($settings.stream_idle_timeout_ms)
        models:
"@
foreach($configuredModel in $settings.models){
 $safeModel=$configuredModel.Replace("'","''")
 $patch += @"

          - id: '$safeModel'
            name: '$safeModel'
            contextWindow: $($settings.context_window)
            maxTokens: $($settings.max_output_tokens)
            reasoningEfforts:
              off: none
              low: low
              medium: medium
              high: high
              xhigh: xhigh
"@
}
}
$patch += "`n- id: spill-policy`n  config:`n    maxInlineBytes: $inlineBytes`n"

if($Headless){
 $patch += "`n- id: compaction-basic`n  config:`n    auto: true`n    thresholdRatio: 0.65`n    retainRatio: 0.25`n    maxTokens: 4096`n"
 $patch += "`n- insert:`n    - id: cdmo-review-tools`n      name: '$ext'`n"
 $patch += "- id: system-prompt`n  config:`n    persona: '$persona'`n"
 foreach($id in @('tool-bash','tool-pwsh','tool-jobs','tool-fs','tool-fs-search','agent-instructions','skill-filesystem','tool-skill','tool-subagent-control','tool-subagent-list-agents','tool-subagent','tool-subagent-fork','tool-workflow','tool-todo','tool-goal','tool-ralph','tool-str-replace-editor','tool-web')){
  $patch += "- id: $id`n  disabled: true`n"
 }
}else{
 $patch += "`n- id: agent-presets`n  config:`n    default: cdmo-review`n"
 $patch += "`n- insert:`n    - id: adqc-upload`n      name: '$uploadExt'`n"
}
$patchPath=Join-Path $env:DSH_HOME 'review.patch.yml'
[IO.File]::WriteAllText($patchPath,$patch,(New-Object System.Text.UTF8Encoding($false)))
if($BuildOnly){Write-Output 'Harness configuration generated (no API request).';return}
if($Headless){
 if(-not $Task){throw 'Task required'}
 & ./node_modules/.bin/dsh.cmd --profile headless --patch $patchPath $Task
}else{
 & ./node_modules/.bin/dsh.cmd --profile web --patch $patchPath --port $Port
}
if($LASTEXITCODE -ne 0){throw "dsh failed: $LASTEXITCODE"}
