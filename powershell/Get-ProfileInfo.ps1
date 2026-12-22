Set-Location "C:\Glow"

Set-PSReadLineOption -PredictionSource HistoryAndPlugin -PredictionViewStyle ListView
oh-my-posh init pwsh --config "C:\Glow\custom\ohmyposh\space.omp.json" | Invoke-Expression