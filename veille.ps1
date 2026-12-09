<#
  Veille TRAP2 - collecte des publications et generation du site.
  Usage :
    powershell -ExecutionPolicy Bypass -File veille.ps1            # collecte + site
    powershell -ExecutionPolicy Bypass -File veille.ps1 -Mode site # regenere seulement le site
  Source : Europe PMC (couvre PubMed, PMC, bioRxiv, medRxiv, Research Square...).
  Fichiers :
    data/articles.json    base de toutes les publications (ne jamais editer a la main)
    data/resumes_fr.json  resumes en francais rediges par l'agent (cle -> {resume, pertinence, date})
    data/a-resumer.json   publications sans resume francais, par priorite (pour l'agent)
    data/journal.log      historique des collectes
    site/index.html       le site genere
#>
param(
  [ValidateSet('all','collect','site')] [string]$Mode = 'all',
  [int]$MaxAResumer = 40
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$Root = $PSScriptRoot
$DataDir = Join-Path $Root 'data'
$SiteDir = Join-Path $Root 'site'
New-Item -ItemType Directory -Force $DataDir, $SiteDir | Out-Null
$Utf8 = New-Object System.Text.UTF8Encoding($false)
# Heure de Paris, que le script tourne sur ce PC ou sur un serveur GitHub (UTC)
$Now = [TimeZoneInfo]::ConvertTimeBySystemTimeZoneId([DateTime]::UtcNow, 'Romance Standard Time')
$Today = $Now.ToString('yyyy-MM-dd')

$ArticlesPath = Join-Path $DataDir 'articles.json'
$ResumesPath  = Join-Path $DataDir 'resumes_fr.json'
$TodoPath     = Join-Path $DataDir 'a-resumer.json'
$LogPath      = Join-Path $DataDir 'journal.log'

# Requete : le modele TRAP2 (Fos2A-iCreER / FosTRAP), dans le titre, le resume ou le texte integral.
$Query = '("TRAP2" AND (Fos OR "c-Fos" OR cFos OR iCreER OR CreER OR CreERT2 OR tamoxifen OR "4-OHT" OR "4-hydroxytamoxifen")) OR "Fos2A-iCreER" OR "FosTRAP" OR "Fos-iCreER" OR "TRAP2 mice" OR "TRAP2 mouse"'

# Themes (cles ASCII ; les libelles francais sont dans site/template.html)
$Themes = [ordered]@{
  cocaine     = '\bcocaine|amphetamine|psychostimulant'
  addiction   = 'addict|drug[- ]seeking|self-administ|opioid|morphine|heroin|fentanyl|alcohol|ethanol|nicotine|relapse|craving|conditioned place preference|withdrawal|substance use'
  cognition   = 'memory|memories|engram|cognit|learning|recall|consolidation|hippocamp|dementia|alzheimer'
  peur        = '\bfear|anxiety|anxious|stress|threat|depress|ptsd|trauma'
  recompense  = 'reward|dopamin|nucleus accumbens|ventral tegmental|motivat'
  douleur     = '\bpain|nocicept|itch|analges'
  social      = '\bsocial|aggress|maternal|parental|mating|sexual'
  metabolisme = 'feeding|hunger|satiety|metabol|thermoreg|obesity|thirst|appetite'
  sommeil     = '\bsleep|arousal|circadian|anesthe'
  methode     = 'method|protocol|clearing|light-sheet|microscop|whole-brain mapping|pipeline|atlas'
}
$Trap2InAbstract = '(?i)TRAP2|FosTRAP|Fos2A|Fos-?iCreER|Fos-?CreER|targeted recombination in active'

function Read-Json($path) {
  if (-not (Test-Path $path)) { return $null }
  $txt = [IO.File]::ReadAllText($path, $Utf8)
  if ([string]::IsNullOrWhiteSpace($txt)) { return $null }
  $obj = $txt | ConvertFrom-Json   # en PS 5.1 un tableau sort en un seul objet : on l'affecte puis le renvoie pour l'enumerer
  return $obj
}
function Write-Json($obj, $path) {
  $json = ConvertTo-Json -InputObject $obj -Depth 8
  [IO.File]::WriteAllText($path, $json, $Utf8)
}
function Get-Text($html) {
  if (-not $html) { return '' }
  $t = $html -replace '(?i)<h4>', "`n" -replace '(?i)</h4>', ' : ' -replace '(?i)</p>|<br\s*/?>', "`n"
  $t = $t -replace '<[^>]+>', ''
  $t = [System.Net.WebUtility]::HtmlDecode($t)
  $t = $t -replace '[ \t]+', ' ' -replace '(\s*\n\s*)+', "`n"
  return $t.Trim()
}
function Invoke-Epmc($url) {
  for ($i = 1; $i -le 3; $i++) {
    try {
      $resp = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 120
      return ([Text.Encoding]::UTF8.GetString($resp.RawContentStream.ToArray()) | ConvertFrom-Json)
    } catch {
      if ($i -eq 3) { throw }
      Start-Sleep -Seconds (10 * $i)
    }
  }
}

function Invoke-Collect {
  $existing = @{}
  $old = Read-Json $ArticlesPath
  $firstRun = ($null -eq $old)
  if ($old) { foreach ($a in $old) { $existing[$a.key] = $a } }

  $results = New-Object System.Collections.ArrayList
  $cursor = '*'
  do {
    $url = 'https://www.ebi.ac.uk/europepmc/webservices/rest/search?query=' + [uri]::EscapeDataString($Query) +
           '&format=json&resultType=core&pageSize=200&cursorMark=' + [uri]::EscapeDataString($cursor)
    $r = Invoke-Epmc $url
    foreach ($x in $r.resultList.result) { [void]$results.Add($x) }
    $next = $r.nextCursorMark
    $done = (-not $next) -or ($next -eq $cursor) -or (@($r.resultList.result).Count -eq 0)
    $cursor = $next
  } while (-not $done)

  # Publications qui citent la cocaine / les psychostimulants dans le texte integral (pas seulement le resume)
  $cocKeys = @{}
  $cq = "($Query) AND (cocaine OR psychostimulant OR amphetamine OR methamphetamine)"
  $cr = Invoke-Epmc ('https://www.ebi.ac.uk/europepmc/webservices/rest/search?query=' + [uri]::EscapeDataString($cq) + '&format=json&resultType=idlist&pageSize=1000')
  foreach ($c in $cr.resultList.result) { $cocKeys["$($c.source):$($c.id)"] = $true }

  $newKeys = New-Object System.Collections.ArrayList
  foreach ($x in $results) {
    $key = "$($x.source):$($x.id)"
    $title = Get-Text $x.title
    $abstract = Get-Text $x.abstractText
    $kw = @($x.keywordList.keyword) -join '; '
    $types = @($x.pubTypeList.pubType)
    $isPreprint = ($x.source -eq 'PPR') -or ($types -contains 'Preprint')
    $isReview = [bool]($types | Where-Object { $_ -match '(?i)review' })
    $journal = $x.journalInfo.journal.title
    if (-not $journal -and $x.bookOrReportDetails) { $journal = $x.bookOrReportDetails.publisher }
    $authors = @($x.authorList.author)
    $lastAff = ''
    if ($authors.Count -gt 0) {
      $la = $authors[$authors.Count - 1]
      if ($la.authorAffiliationDetailsList) { $lastAff = @($la.authorAffiliationDetailsList.authorAffiliation)[0].affiliation }
      elseif ($la.affiliation) { $lastAff = $la.affiliation }
    }
    $hay = ("$title $abstract $kw").ToLower()
    $thList = @($Themes.Keys | Where-Object { $hay -match $Themes[$_] })
    if ($cocKeys.ContainsKey($key) -and $thList -notcontains 'cocaine') { $thList += 'cocaine_txt' }
    $fullText = @($x.fullTextUrlList.fullTextUrl)
    $freeUrl = ($fullText | Where-Object { $_.availabilityCode -in @('OA','F') -and $_.documentStyle -eq 'html' } | Select-Object -First 1).url
    if (-not $freeUrl) { $freeUrl = ($fullText | Where-Object { $_.availabilityCode -in @('OA','F') } | Select-Object -First 1).url }
    if (-not $freeUrl -and $x.pmcid) { $freeUrl = "https://pmc.ncbi.nlm.nih.gov/articles/$($x.pmcid)/" }
    $pubDate = $x.firstPublicationDate
    if (-not $pubDate) { $pubDate = "$($x.pubYear)-01-01" }

    $added = $null
    if ($existing.ContainsKey($key)) { $added = $existing[$key].added }
    if (-not $added) {
      if ($firstRun) { $added = $pubDate } else { $added = $Today; [void]$newKeys.Add($key) }
    }

    $existing[$key] = [ordered]@{
      key = $key; source = $x.source; id = $x.id; pmid = $x.pmid; pmcid = $x.pmcid; doi = $x.doi
      title = $title; authors = $x.authorString; lastAuthorAffiliation = $lastAff
      journal = $journal; year = $x.pubYear; pubDate = $pubDate
      isPreprint = $isPreprint; isReview = $isReview; openAccess = ($x.isOpenAccess -eq 'Y' -or [bool]$freeUrl)
      freeUrl = $freeUrl; citedBy = $x.citedByCount
      isMeeting = [bool]((-not $abstract) -and ($title -match '(?i)abstracts|meeting|proceedings|festival|congress|symposium|conference'))
      trap2InAbstract = [bool]("$title $abstract $kw" -match $Trap2InAbstract)
      themes = $thList; keywords = $kw; abstract = $abstract; added = $added
    }
  }

  $all = @($existing.Values | Sort-Object { $_.pubDate } -Descending)
  Write-Json $all $ArticlesPath
  $line = "$($Now.ToString('yyyy-MM-dd HH:mm')) | total=$($all.Count) | nouveaux=$($newKeys.Count) | $($newKeys -join ',')"
  [IO.File]::AppendAllText($LogPath, $line + "`r`n", $Utf8)
  Write-Output "Collecte : $($results.Count) resultats Europe PMC, $($all.Count) en base, $($newKeys.Count) nouveaux."
  if ($newKeys.Count) { Write-Output ("Nouveaux : " + ($newKeys -join ', ')) }
}

function Get-Resumes {
  $h = @{}
  $r = Read-Json $ResumesPath
  if ($r) { foreach ($p in $r.PSObject.Properties) { $h[$p.Name] = $p.Value } }
  return $h
}

function Write-Todo {
  $all = @(Read-Json $ArticlesPath)
  $res = Get-Resumes
  $todo = @($all | Where-Object { -not $res.ContainsKey($_.key) })
  # Priorite : nouveaux (14 j), cocaine, addiction/cognition, puis plus recents
  $cut = (Get-Date).AddDays(-14).ToString('yyyy-MM-dd')
  $ranked = $todo | Sort-Object `
    @{ Expression = { if ($_.added -ge $cut) { 0 } else { 1 } } }, `
    @{ Expression = { if ($_.themes -contains 'cocaine' -or $_.themes -contains 'cocaine_txt') { 0 } elseif ($_.themes -contains 'addiction' -or $_.themes -contains 'cognition') { 1 } else { 2 } } }, `
    @{ Expression = { $_.pubDate }; Descending = $true }
  $items = @($ranked | Select-Object -First $MaxAResumer | ForEach-Object {
    [ordered]@{ key = $_.key; title = $_.title; authors = $_.authors; journal = $_.journal; pubDate = $_.pubDate
                themes = $_.themes; isPreprint = $_.isPreprint; isReview = $_.isReview; abstract = $_.abstract }
  })
  Write-Json ([ordered]@{ restants = $todo.Count; liste = $items }) $TodoPath
  Write-Output "A resumer : $($todo.Count) publications sans resume francais ($($items.Count) dans a-resumer.json)."
}

function Invoke-Site {
  $all = @(Read-Json $ArticlesPath)
  $res = Get-Resumes
  $out = foreach ($a in $all) {
    $r = $res[$a.key]
    [ordered]@{
      k = $a.key; src = $a.source; pmid = $a.pmid; pmcid = $a.pmcid; doi = $a.doi; t = $a.title; au = $a.authors
      aff = $a.lastAuthorAffiliation; j = $a.journal; d = $a.pubDate; pre = $a.isPreprint; rev = $a.isReview
      oa = $a.openAccess; meet = $a.isMeeting; free = $a.freeUrl; cit = $a.citedBy; inAbs = $a.trap2InAbstract; th = $a.themes
      ab = $a.abstract; add = $a.added
      fr = $(if ($r) { $r.resume } else { $null }); pert = $(if ($r) { $r.pertinence } else { $null })
    }
  }
  $data = ConvertTo-Json -InputObject @($out) -Depth 6 -Compress
  $meta = ConvertTo-Json -InputObject ([ordered]@{ maj = $Now.ToString('yyyy-MM-dd HH:mm'); total = $all.Count }) -Compress
  $tpl = [IO.File]::ReadAllText((Join-Path $SiteDir 'template.html'), $Utf8)
  $html = $tpl.Replace('/*__DATA__*/[]', $data).Replace('/*__META__*/{}', $meta)
  [IO.File]::WriteAllText((Join-Path $SiteDir 'index.html'), $html, $Utf8)
  Write-Output "Site genere : $(Join-Path $SiteDir 'index.html') ($($all.Count) publications, $($res.Count) resumees en francais)."
}

if ($Mode -in 'all','collect') { Invoke-Collect }
if ($Mode -in 'all','site') { Invoke-Site }
