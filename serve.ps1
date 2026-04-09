$env:PATH = "C:\Users\rapha\AppData\Roaming\fnm\node-versions\v10.24.1\installation;$env:PATH"
Write-Host "Node: $(node --version)"
npx gulp serve
