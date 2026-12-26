$ErrorActionPreference = "Continue"
$log = "G:\source\KishuIzonMojiTenkenKoubou\finish339.log"
Set-Location "G:\source\KishuIzonMojiTenkenKoubou"
"=== finish339 start $(Get-Date -Format o)" | Out-File -FilePath $log -Encoding utf8
git config user.name "oogamiyuta" 2>&1 | Out-File -FilePath $log -Append -Encoding utf8
git config user.email "oogamiyuta@users.noreply.github.com" 2>&1 | Out-File -FilePath $log -Append -Encoding utf8
git add -A 2>&1 | Out-File -FilePath $log -Append -Encoding utf8
$st = git status --porcelain
if ($st) {
  git commit -m "Initial commit: Teishutsu-saki kishu-izon moji tenken koubou (free edition)" 2>&1 | Out-File -FilePath $log -Append -Encoding utf8
} else {
  "nothing to commit" | Out-File -FilePath $log -Append -Encoding utf8
}
git log --oneline -3 2>&1 | Out-File -FilePath $log -Append -Encoding utf8
gh auth status 2>&1 | Out-File -FilePath $log -Append -Encoding utf8
$exists = gh repo view oogamiyuta/KishuIzonMojiTenkenKoubou --json name 2>&1
if ($LASTEXITCODE -eq 0) {
  "repo exists" | Out-File -FilePath $log -Append -Encoding utf8
  git remote add origin https://github.com/oogamiyuta/KishuIzonMojiTenkenKoubou.git 2>&1 | Out-File -FilePath $log -Append -Encoding utf8
  git branch -M main 2>&1 | Out-File -FilePath $log -Append -Encoding utf8
  gh auth setup-git 2>&1 | Out-File -FilePath $log -Append -Encoding utf8
  git push -u origin main 2>&1 | Out-File -FilePath $log -Append -Encoding utf8
} else {
  gh repo create oogamiyuta/KishuIzonMojiTenkenKoubou --public --source=. --remote=origin --push 2>&1 | Out-File -FilePath $log -Append -Encoding utf8
}
gh repo view oogamiyuta/KishuIzonMojiTenkenKoubou --json url,visibility 2>&1 | Out-File -FilePath $log -Append -Encoding utf8
"=== finish339 end $(Get-Date -Format o)" | Out-File -FilePath $log -Append -Encoding utf8
