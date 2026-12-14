# PDF編集ツール - ローカル橋渡しサーバー(PowerShell版)
#
# 旧server.py(旧PdfEditorServer.exeのビルド元、2026-09-10に削除)と全く同じ
# 役割を、コンパイル不要なPowerShellスクリプトとして再実装したもの。目的は、
# この橋渡しサーバー自体をindex.html/マニュアルと同じ「ダウンロードして
# ローカルファイルを上書きする」自動更新の仕組みに乗せられるようにすること
# (コンパイル済みEXEはこの方式に乗せられず、修正のたびに手動での再配布が
# 必要だった)。
#
# 2026-09-10、実機での動作確認・server.pyとのバイト単位の突き合わせ検証を
# 終え、open_in_pdf_editor.ps1(旧open_in_pdf_editor.vbsの後継)から起動する
# 本番の橋渡しサーバーとして既に切り替え済み。以後の更新は
# update_checker.ps1が自動配布する。
#
# 127.0.0.1のみでリッスン(ネットワークからは到達不可)。index.htmlを通常の
# 静的ファイルとして配信するほか、5つの追加エンドポイントを持つ:
#
#   GET  /__load    ローカルで選択されたPDFのバイト列をJSONでページへ渡す
#                  (file://ページはブラウザの制約で任意のローカルファイルを
#                  読めないため)
#   POST /__save    編集後のPDFバイト列を同じパスへ書き戻す。あるパスへの
#                  最初の保存時のみ、編集前のオリジナルの一度きりの
#                  "<name>.bak"バックアップを作る(既に存在する場合は作らない)。
#                  ただし、ボディにbackupCopy:trueがあるとき(index.htmlの
#                  自動保存。2026-11-17)は、.bakではなく、ふつうのPDFの
#                  "<元の名前>_元のファイル.pdf"を、まだ無いときだけ作る
#                  (作れなければ、元のファイルは置き換えずに500を返す)。
#                  この自動保存は、ボディのexpectedHash(/__loadや前回の/__saveが返した
#                  中身のSHA-256)と、今のファイルが同じときだけ置き換える。違う・無い
#                  (移動・改名)・値が無いときは、何もせず409を返す
#   GET  /__font    Windowsライセンスのシステムフォント(MSゴシック/明朝、
#                  游ゴシック等)を1書体分抽出してJSONで返す。許可された
#                  キーのみ受け付ける(下記FontDefs参照)。フォントファイル
#                  自体はこのツールに同梱・再配布されず、その場でこのPCから
#                  読み取るのみ。
#   POST /__decrypt 送られてきたPDFバイト列の暗号化を、指定パスワード
#                  (空文字列も可 -- オーナーパスワードのみのPDF向け)で
#                  解除して返す。同梱のqpdf.exe(Apache-2.0、qpdf\配下)を
#                  一時ファイル経由で呼び出すだけで、ファイルパスは一切
#                  受け取らない -- index.html側が既に読み込んでいるPDFの
#                  バイト列に対してのみ動作する。
#   POST /__encrypt 送られてきたPDFバイト列に、指定パスワード(1つ、
#                  ユーザー/オーナー両方に同じ値を使う)で256bit AES暗号化を
#                  かけて返す。同じくqpdf.exe経由。
#
# 実際のファイルパスは/__loadのURLには一切含めない。open_in_pdf_editor.vbsが
# 短命な一時ファイルにパスを書き込み、URLにはランダムな数値トークンのみを
# 渡す。/__saveはJSONボディ(URLではなく)でパスを受け取る -- 既にページが
# /__load経由でパスを学習済みのため。このサーバー自身が過去に配信した
# パスにしか書き込めないよう制限している(下記参照)。

param(
  # この既定値は起動時に-Portで上書きされるので実際は使われない
  # (open_in_pdf_editor.ps1が明示的に指定する)が、単独起動時のフォール
  # バックとしても合わせておく必要がある -- 変更する場合はopen_in_pdf_editor.ps1
  # の$Portも必ず同じ値に変更すること。
  [int]$Port = 8743
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$ToolDir = Split-Path -Parent $MyInvocation.MyCommand.Path

# このサーバーが/__load経由で実際に渡したパス(元のパスと、ダウンロード
# ボタンが同じフォルダへの保存に使う"_編集済み"派生パスの両方)。/__save は
# これに含まれるパスにしか書き込まない -- ループバックポートを直接叩く
# 他のローカルプロセスに対する多層防御。Windowsのパスは大文字小文字を
# 区別しないため、既定の(大文字小文字を区別する)比較のままだと将来
# どこかで大文字小文字の違うパス文字列が渡された場合に正規の保存が
# 誤って拒否され得る -- OrdinalIgnoreCaseで構築する。
$Script:ServedPaths = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)

# 編集後のPDFの保存名「<元の名前>_<番号>.pdf」(index.htmlのnextEditedFileName()参照)を許可するための、
# 「番号を除いた名前」の一覧。/__loadが渡した元ファイルごとに、(1)元の名前そのもの、(2)元の名前の末尾が
# 「_数字」ならそれを除いたもの(「見積_2.pdf」を開いた場合の「見積_3.pdf」用)の2つを、フォルダ込みの
# フルパス(拡張子なし)で登録する。保存名は、この一覧のどれかに「_数字.pdf」を付けた形に限る。
# 番号は保存のたびに増えて数が決まらないので、ServedPathsへ1つずつ登録する方式は使えない。
# 数字だけを許す形なので、フォルダの区切りや「..」は入り込めず、必ず元ファイルと同じフォルダに保存される。
$Script:SaveCopyPrefixes = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)

function Test-SaveCopyPath([string]$Path) {
  if ([string]::IsNullOrEmpty($Path)) { return $false }
  if (-not ($Path -match '^(?<prefix>.+)_\d{1,9}\.pdf$')) { return $false }
  return $Script:SaveCopyPrefixes.Contains($Matches['prefix'])
}

# フォントキー -> 既に抽出済みのバイト列。同じシステムフォントで再選択/
# 再エクスポートするたびに(数MBの)元ファイルを読み直さないためのキャッシュ。
$Script:FontCache = @{}

# key -> フォントファイル内で探す書体名、候補ファイル名(見つかった順に採用)
$FontDefs = @{
  "msgothic"          = @{ Family = "MS Gothic";  Candidates = @("msgothic.ttc") }
  "mspgothic"         = @{ Family = "MS PGothic"; Candidates = @("msgothic.ttc") }
  "msmincho"          = @{ Family = "MS Mincho";  Candidates = @("msmincho.ttc") }
  "mspmincho"         = @{ Family = "MS PMincho"; Candidates = @("msmincho.ttc") }
  "yugothic-regular"  = @{ Family = "Yu Gothic";  Candidates = @("YuGothR.ttc", "YuGoth.ttc") }
  "yugothic-bold"     = @{ Family = "Yu Gothic";  Candidates = @("YuGothB.ttc") }
}

$WindowsFontsDir = Join-Path $env:WINDIR "Fonts"
$FontsRegKey = "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"

# 同梱のqpdf.exe(Apache-2.0ライセンス、qpdf\配下にqpdf30.dll等の依存DLLと
# 一緒に配置 -- VC++再頒布可能パッケージのインストールを前提にしないため)。
# バージョン更新は自動配布の対象外(index.html等と違い頻繁に変わるもの
# ではないため) -- 更新する場合は配布用ZIPの作り直しで対応する。
$QpdfExe = Join-Path $ToolDir "qpdf\qpdf.exe"

# ----------------------------------------------------------------------
# ビッグエンディアン読み取りヘルパー -- SFNT/TTCフォーマットは全てビッグ
# エンディアンだが、[BitConverter]は既定でリトルエンディアンのため、
# server.pyのstruct.unpack(">...")と同じ結果になるよう手書きする。
# ----------------------------------------------------------------------
function Read-UInt16BE([byte[]]$Buf, [int]$Offset) {
  return ([int]$Buf[$Offset] -shl 8) -bor [int]$Buf[$Offset + 1]
}
function Read-UInt32BE([byte[]]$Buf, [int]$Offset) {
  return ([uint32]$Buf[$Offset] -shl 24) -bor ([uint32]$Buf[$Offset + 1] -shl 16) -bor ([uint32]$Buf[$Offset + 2] -shl 8) -bor [uint32]$Buf[$Offset + 3]
}
function Read-Tag([byte[]]$Buf, [int]$Offset) {
  return [System.Text.Encoding]::ASCII.GetString($Buf, $Offset, 4)
}
function Write-UInt32BE([byte[]]$Buf, [int]$Offset, [uint32]$Value) {
  $Buf[$Offset]     = [byte](($Value -shr 24) -band 0xFF)
  $Buf[$Offset + 1] = [byte](($Value -shr 16) -band 0xFF)
  $Buf[$Offset + 2] = [byte](($Value -shr 8) -band 0xFF)
  $Buf[$Offset + 3] = [byte]($Value -band 0xFF)
}

function Read-TableDirectory([byte[]]$Buf, [int]$Offset) {
  $numTables = Read-UInt16BE $Buf ($Offset + 4)
  $entries = @()
  $dirStart = $Offset + 12
  for ($i = 0; $i -lt $numTables; $i++) {
    $entryOff = $dirStart + $i * 16
    $entries += [PSCustomObject]@{
      Tag      = Read-Tag $Buf $entryOff
      Checksum = Read-UInt32BE $Buf ($entryOff + 4)
      Offset   = Read-UInt32BE $Buf ($entryOff + 8)
      Length   = Read-UInt32BE $Buf ($entryOff + 12)
    }
  }
  return $entries
}

function Decode-NameTable([byte[]]$NameTableBytes) {
  $count = Read-UInt16BE $NameTableBytes 2
  $stringOffset = Read-UInt16BE $NameTableBytes 4
  $best = $null
  $bestPriority = [int]::MaxValue
  for ($i = 0; $i -lt $count; $i++) {
    $recOff = 6 + $i * 12
    $platformId = Read-UInt16BE $NameTableBytes $recOff
    $nameId     = Read-UInt16BE $NameTableBytes ($recOff + 6)
    $length     = Read-UInt16BE $NameTableBytes ($recOff + 8)
    $offset     = Read-UInt16BE $NameTableBytes ($recOff + 10)
    if ($nameId -ne 1 -and $nameId -ne 4 -and $nameId -ne 16) { continue }
    $rawStart = $stringOffset + $offset
    if ($rawStart + $length -gt $NameTableBytes.Length) { continue }
    $text = $null
    if ($platformId -eq 3) {
      try { $text = [System.Text.Encoding]::BigEndianUnicode.GetString($NameTableBytes, $rawStart, $length) } catch { continue }
    } elseif ($platformId -eq 1) {
      try { $text = [System.Text.Encoding]::ASCII.GetString($NameTableBytes, $rawStart, $length) } catch { continue }
    } else {
      continue
    }
    $priority = switch ($nameId) { 1 { 0 }; 16 { 1 }; 4 { 2 } }
    if ($priority -lt $bestPriority) { $bestPriority = $priority; $best = $text }
  }
  return $best
}

function Get-FaceFamilyName([byte[]]$Buf, [int]$FaceSfntOffset) {
  $entries = Read-TableDirectory $Buf $FaceSfntOffset
  $nameEntry = $entries | Where-Object { $_.Tag -eq "name" } | Select-Object -First 1
  if (-not $nameEntry) { return $null }
  $nameBytes = New-Object byte[] $nameEntry.Length
  [Array]::Copy($Buf, $nameEntry.Offset, $nameBytes, 0, $nameEntry.Length)
  return Decode-NameTable $nameBytes
}

function Find-FaceIndex([byte[]]$Buf, [string]$TargetFamily) {
  $magic = Read-Tag $Buf 0
  if ($magic -ne "ttcf") { return 0 } # コレクションでない単体フォントは面が1つだけ
  $numFonts = Read-UInt32BE $Buf 8
  for ($i = 0; $i -lt $numFonts; $i++) {
    $off = Read-UInt32BE $Buf (12 + $i * 4)
    if ((Get-FaceFamilyName $Buf $off) -eq $TargetFamily) { return $i }
  }
  return -1
}

# SFNTのテーブルは4バイト境界にゼロパディングされる必要がある --
# チェックサム計算(Get-SfntChecksum)とテーブル本体の再パック(Extract-Face)の
# 両方で同じパディングが必要になるため、共通ヘルパーに切り出す。
#
# 【戻り値の「,」は外さない】PowerShellは、関数が返す配列を、1要素(ここでは1バイト)ずつばらして返す。
# 「,」で包まないと、数MBの表が、1バイトずつの配列(Object[])になり、数秒〜数十秒かかる(2026-12-14に直した)。
function Get-PaddedTo4Bytes([byte[]]$Data) {
  $pad = (4 - ($Data.Length % 4)) % 4
  if ($pad -eq 0) { return ,$Data }
  $padded = New-Object byte[] ($Data.Length + $pad)
  [Array]::Copy($Data, $padded, $Data.Length)
  return ,$padded
}

function Get-SfntChecksum([byte[]]$Data) {
  $Data = Get-PaddedTo4Bytes $Data
  # PowerShellは0xFFFFFFFFのような0x7FFFFFFFを超える16進リテラルを符号付き
  # Int32(つまり-1)として解釈するため、"-band 0xFFFFFFFF"による32bitマスクは
  # 実質no-opになり、合計がuint32の範囲を超えた際にキャスト例外を起こす。
  # [uint64]で加算し、10進の4294967296で剰余を取ることでこの罠を回避する。
  [uint64]$total = 0
  for ($i = 0; $i -lt $Data.Length; $i += 4) {
    $word = Read-UInt32BE $Data $i
    $total = ($total + [uint64]$word) % 4294967296
  }
  return [uint32]$total
}

function Extract-Face([byte[]]$Buf, [int]$FaceIndex) {
  $magic = Read-Tag $Buf 0
  if ($magic -eq "ttcf") {
    $sfntOffset = Read-UInt32BE $Buf (12 + $FaceIndex * 4)
  } else {
    $sfntOffset = 0
  }

  $entries = Read-TableDirectory $Buf $sfntOffset
  $sfntVersionBytes = New-Object byte[] 4
  [Array]::Copy($Buf, $sfntOffset, $sfntVersionBytes, 0, 4)
  $numTables = $entries.Count

  $entrySelector = 0
  if ($numTables -gt 0) { $entrySelector = [int][Math]::Floor([Math]::Log($numTables, 2)) }
  $searchRange = [Math]::Pow(2, $entrySelector) * 16
  $rangeShift = $numTables * 16 - $searchRange

  $headerStream = New-Object System.IO.MemoryStream
  $headerStream.Write($sfntVersionBytes, 0, 4)
  $tmp = New-Object byte[] 2
  $writeU16 = {
    param($val)
    $b = New-Object byte[] 2
    $b[0] = [byte](($val -shr 8) -band 0xFF); $b[1] = [byte]($val -band 0xFF)
    $headerStream.Write($b, 0, 2)
  }
  & $writeU16 $numTables
  & $writeU16 ([int]$searchRange)
  & $writeU16 $entrySelector
  & $writeU16 ([int]$rangeShift)

  $bodyStart = 12 + $numTables * 16
  $newEntries = @()
  $bodyChunks = New-Object System.Collections.Generic.List[byte[]]
  $cursor = $bodyStart
  foreach ($e in $entries) {
    $data = New-Object byte[] $e.Length
    [Array]::Copy($Buf, $e.Offset, $data, 0, $e.Length)
    $data = Get-PaddedTo4Bytes $data
    $newEntries += [PSCustomObject]@{ Tag = $e.Tag; Checksum = $e.Checksum; Offset = $cursor; Length = $e.Length }
    $bodyChunks.Add($data)
    $cursor += $data.Length
  }

  $dirStream = New-Object System.IO.MemoryStream
  foreach ($ne in $newEntries) {
    $tagBytes = [System.Text.Encoding]::ASCII.GetBytes($ne.Tag)
    $dirStream.Write($tagBytes, 0, 4)
    $buf4 = New-Object byte[] 4
    Write-UInt32BE $buf4 0 ([uint32]$ne.Checksum); $dirStream.Write($buf4, 0, 4)
    Write-UInt32BE $buf4 0 ([uint32]$ne.Offset); $dirStream.Write($buf4, 0, 4)
    Write-UInt32BE $buf4 0 ([uint32]$ne.Length); $dirStream.Write($buf4, 0, 4)
  }

  $outStream = New-Object System.IO.MemoryStream
  $headerBytes = $headerStream.ToArray()
  $outStream.Write($headerBytes, 0, $headerBytes.Length)
  $dirBytes = $dirStream.ToArray()
  $outStream.Write($dirBytes, 0, $dirBytes.Length)
  foreach ($chunk in $bodyChunks) { $outStream.Write($chunk, 0, $chunk.Length) }

  $fontBytes = $outStream.ToArray()

  $headIdx = -1
  for ($i = 0; $i -lt $newEntries.Count; $i++) { if ($newEntries[$i].Tag -eq "head") { $headIdx = $i; break } }
  if ($headIdx -ge 0) {
    $headOff = $newEntries[$headIdx].Offset
    $fontBytes[$headOff + 8] = 0; $fontBytes[$headOff + 9] = 0; $fontBytes[$headOff + 10] = 0; $fontBytes[$headOff + 11] = 0
    # フォント全体(checkSumAdjustmentを0にした状態)の検査値は、「見出し+表の目録」の検査値と、各表の検査値(元の目録に
    # 書いてある値。表は4バイト境界に詰めてあるので、全体の和は、表ごとの和の合計に等しい)の合計になる。
    # 以前は、数MBある本体を、1バイトずつのPowerShellの繰り返しで全部足していて、1つの書体で30〜200秒かかった(2026-12-14)。
    # Windowsの5つの書体(6面)で、以前の計算と、結果がバイト単位で同じことを確認済み。
    [uint64]$checksum = [uint64](Get-SfntChecksum $headerBytes)
    $checksum = ($checksum + [uint64](Get-SfntChecksum $dirBytes)) % 4294967296
    foreach ($ne in $newEntries) { $checksum = ($checksum + [uint64]$ne.Checksum) % 4294967296 }
    # 0xB1B0AFBA(10進2981146554)はSFNT "head"テーブルのcheckSumAdjustment用
    # マジックナンバー。16進リテラルのまま書くとPowerShellがInt32の負数
    # (-1313820742)として解釈し、減算結果がuint32の範囲を超えてキャスト例外に
    # なるため、10進で書いて[uint64]で計算し4294967296の剰余で32bitに収める。
    $adjustment = ((2981146554 - [uint64]$checksum) + 4294967296) % 4294967296
    Write-UInt32BE $fontBytes ($headOff + 8) ([uint32]$adjustment)
  }

  return ,$fontBytes # 「,」の理由は、Get-PaddedTo4Bytesの上のコメント
}

function Resolve-SystemFont([string]$Key) {
  if (-not $FontDefs.ContainsKey($Key)) { return $null, "unknown font key" }
  $def = $FontDefs[$Key]

  $regFiles = @{}
  try {
    $props = Get-ItemProperty -Path $FontsRegKey -ErrorAction Stop
    foreach ($p in $props.PSObject.Properties) {
      if ($p.Name -notmatch '^PS(Path|ParentPath|ChildName|Drive|Provider)$') { $regFiles[$p.Value.ToString().ToLower()] = $true }
    }
  } catch { }

  $path = $null
  foreach ($cand in $def.Candidates) {
    if ($regFiles.ContainsKey($cand.ToLower())) { $path = Join-Path $WindowsFontsDir $cand; break }
  }
  if (-not $path) {
    foreach ($cand in $def.Candidates) {
      $p = Join-Path $WindowsFontsDir $cand
      if (Test-Path $p -PathType Leaf) { $path = $p; break }
    }
  }
  if (-not $path) { return $null, "font file not found on this PC" }

  try {
    $buf = [System.IO.File]::ReadAllBytes($path)
  } catch {
    return $null, $_.Exception.Message
  }

  $idx = Find-FaceIndex $buf $def.Family
  if ($idx -lt 0) { return $null, "expected font face not found inside $path" }

  try {
    $fontBytes = Extract-Face $buf $idx
    return $fontBytes, $null
  } catch {
    return $null, "failed to read font: $($_.Exception.Message)"
  }
}

# ----------------------------------------------------------------------
# セキュリティ: 自分自身のページ以外からのリクエストを拒否する。
# ----------------------------------------------------------------------
function Test-FromThisToolsOwnPage([System.Net.HttpListenerRequest]$Request) {
  $expected = "http://127.0.0.1:$Port"
  $origin = $Request.Headers["Origin"]
  if ($origin) { return $origin -eq $expected }
  $referer = $Request.Headers["Referer"]
  if ($referer) { return ($referer -eq $expected) -or $referer.StartsWith("$expected/") -or $referer.StartsWith("$expected?") }
  return $true
}

function Send-JsonResponse([System.Net.HttpListenerResponse]$Response, [int]$StatusCode, [hashtable]$Obj, [System.Net.HttpListenerRequest]$Request) {
  $json = $Obj | ConvertTo-Json -Compress -Depth 10
  $bytes = [System.Text.Encoding]::UTF8.GetBytes($json)
  $Response.StatusCode = $StatusCode
  $Response.ContentType = "application/json; charset=utf-8"
  $Response.Headers.Add("Cache-Control", "no-store")
  $Response.ContentLength64 = $bytes.Length
  # Send-Error/Handle-StaticFileと同じ理由でHEADは本文を書かない。今のルーティング
  # ではHEADがこの関数まで届くことはないが(HEAD/GETは常にHandle-StaticFileへ)、
  # 将来ここへ届く経路が増えても同じ抜けを再発させないための一貫した防御。
  if (-not $Request -or $Request.HttpMethod -ne "HEAD") {
    $Response.OutputStream.Write($bytes, 0, $bytes.Length)
  }
  $Response.OutputStream.Close()
}

function Send-Error([System.Net.HttpListenerResponse]$Response, [int]$StatusCode, [string]$Message, [System.Net.HttpListenerRequest]$Request) {
  $bytes = [System.Text.Encoding]::UTF8.GetBytes($Message)
  $Response.StatusCode = $StatusCode
  $Response.ContentType = "text/plain; charset=utf-8"
  $Response.ContentLength64 = $bytes.Length
  # HEADは本文を書かない(Handle-StaticFileと同じ理由 -- 上のコメント参照)。
  if (-not $Request -or $Request.HttpMethod -ne "HEAD") {
    $Response.OutputStream.Write($bytes, 0, $bytes.Length)
  }
  $Response.OutputStream.Close()
}

# 自動保存の「開いた時点と中身が同じか」の確認に使う。日時や大きさではなく、中身そのものを比べる。
# $Sourceは、バイト配列かStream。
function Get-Sha256Hex($Source) {
  $sha = [System.Security.Cryptography.SHA256]::Create()
  try { return [BitConverter]::ToString($sha.ComputeHash($Source)).Replace("-", "") } finally { $sha.Dispose() }
}

function Get-PdfFileSha256([string]$Path) {
  $stream = [System.IO.File]::OpenRead($Path)
  try { return Get-Sha256Hex $stream } finally { $stream.Dispose() }
}

function Handle-Load([System.Net.HttpListenerRequest]$Request, [System.Net.HttpListenerResponse]$Response) {
  $qs = [System.Web.HttpUtility]::ParseQueryString($Request.Url.Query)
  $token = $qs["open"]
  if (-not $token -or $token -notmatch '^\d+$') { Send-Error $Response 400 "invalid token" $Request; return }

  $tokenFile = Join-Path ([System.IO.Path]::GetTempPath()) "pdf_editor_$token.path"
  if (-not (Test-Path $tokenFile -PathType Leaf)) { Send-Error $Response 404 "token expired or not found" $Request; return }
  try {
    # utf-8-sig: ADODB.Streamがcharset "utf-8"で保存すると常にBOM付きになる
    $pdfPath = [System.IO.File]::ReadAllText($tokenFile, [System.Text.Encoding]::UTF8)
  } finally {
    Remove-Item $tokenFile -Force -ErrorAction SilentlyContinue
  }

  # 利用者のPDFのパスは、必ず-LiteralPathで扱う(Handle-Saveも同じ)。名前に半角の[ ]があると、-Pathでは
  # 「あいまい検索の記号」になり、開けない/似た名前の別のファイルに一致する。
  if (-not $pdfPath.ToLower().EndsWith(".pdf") -or -not (Test-Path -LiteralPath $pdfPath -PathType Leaf)) {
    Send-Error $Response 400 "not a pdf file" $Request; return
  }

  try {
    $data = [System.IO.File]::ReadAllBytes($pdfPath)
  } catch {
    Send-Error $Response 500 $_.Exception.Message $Request; return
  }

  [void]$Script:ServedPaths.Add($pdfPath)
  # ダウンロードボタンが元ファイルと同じフォルダへ保存する際に使う
  # "_編集済み"派生パスも同時に事前登録しておく(index.htmlのexportPdf()/
  # sameFolderSavePath()参照) -- /__save自身の許可リストはこのままで、
  # ここで登録するパスが増えるだけ。
  $ext = [System.IO.Path]::GetExtension($pdfPath)
  $base = $pdfPath.Substring(0, $pdfPath.Length - $ext.Length)
  [void]$Script:ServedPaths.Add($base + "_編集済み" + $ext) # 旧版のindex.html(保存名が「_編集済み」固定だった頃)のため
  # 現行のindex.htmlの保存名「<元の名前>_<番号>.pdf」用(Test-SaveCopyPath参照)。JS側のnextEditedFileName()と同じ規則。
  [void]$Script:SaveCopyPrefixes.Add($base)
  $leafBase = [System.IO.Path]::GetFileNameWithoutExtension($pdfPath)
  if ($leafBase -match '^(?<stem>.+)_\d{1,9}$') {
    [void]$Script:SaveCopyPrefixes.Add($base.Substring(0, $base.Length - ($leafBase.Length - $Matches['stem'].Length)))
  }

  Send-JsonResponse $Response 200 @{
    filename = [System.IO.Path]::GetFileName($pdfPath)
    path     = $pdfPath
    data     = [Convert]::ToBase64String($data)
    hash     = Get-Sha256Hex $data # 自動保存が、上書きの前に「開いた時点と同じ中身か」を確かめるため
  } $Request
}

function Handle-Font([System.Net.HttpListenerRequest]$Request, [System.Net.HttpListenerResponse]$Response) {
  $qs = [System.Web.HttpUtility]::ParseQueryString($Request.Url.Query)
  # nameパラメータ自体が無いと$qs["name"]は$nullを返し、Hashtable.ContainsKey($null)
  # は(存在しないキーとしてFalseを返すのではなく)例外を投げる -- 先に
  # $nullチェックしてから渡す。
  $key = $qs["name"]
  if (-not $key -or -not $FontDefs.ContainsKey($key)) { Send-Error $Response 400 "unknown font key" $Request; return }

  if ($Script:FontCache.ContainsKey($key)) {
    $data = $Script:FontCache[$key]
  } else {
    $data, $err = Resolve-SystemFont $key
    if ($err) { Send-Error $Response 404 $err $Request; return }
    $Script:FontCache[$key] = $data
  }

  Send-JsonResponse $Response 200 @{ name = $key; data = [Convert]::ToBase64String($data) } $Request
}

function Handle-Save([System.Net.HttpListenerRequest]$Request, [System.Net.HttpListenerResponse]$Response) {
  if ($Request.ContentLength64 -le 0 -or $Request.ContentLength64 -gt 200MB) { Send-Error $Response 400 "invalid content length" $Request; return }

  $reader = New-Object System.IO.StreamReader($Request.InputStream, [System.Text.Encoding]::UTF8)
  $bodyText = $reader.ReadToEnd()
  $reader.Close()

  try {
    $body = $bodyText | ConvertFrom-Json
    $pdfPath = $body.path
    $data = [Convert]::FromBase64String($body.data)
    # 自動保存(index.html)が付ける印。元の内容の控え「<元の名前>_元のファイル.pdf」を、まだ無いときだけ作らせる。
    $wantBackupCopy = ($body.backupCopy -eq $true)
    # 自動保存が付ける、開いた時点(または前回の自動保存)の中身の値(/__loadと/__saveが返すhash)。
    $expectedHash = [string]$body.expectedHash
  } catch {
    Send-Error $Response 400 "malformed request" $Request; return
  }

  # do_POSTの直後ではなく、ボディを読み切った後にここで確認する
  # (server.py側のdo_POST自身のコメントを参照 -- ボディを読まずに閉じると
  # OS側がTCP RSTを送り得て、既に書いたはずの403応答が消えてしまう場合が
  # ある。ここでは順序が違ってもPowerShellのHttpListenerが同様の問題を
  # 起こすかは未検証だが、念のため同じ順序を踏襲している)。
  if (-not (Test-FromThisToolsOwnPage $Request)) { Send-Error $Response 403 "forbidden" $Request; return }

  if (-not (Test-SaveCopyPath $pdfPath) -and -not $Script:ServedPaths.Contains($pdfPath)) { Send-Error $Response 403 "unknown path" $Request; return }
  if (-not $pdfPath.ToLower().EndsWith(".pdf")) { Send-Error $Response 400 "not a pdf path" $Request; return }

  # 番号付きの保存名(<元の名前>_<番号>.pdf。旧版の「_編集済み」は含まない)は、既に同じ名前の
  # ファイルがあっても、置き換えない: 空いている次の番号(同じ桁数)で保存する。番号は、PDFを開いている間だけ
  # 数えるので、翌日に同じ元ファイルから保存すると、また「_1」になる。ここで置き換えてしまうと、前回の保存や、
  # ページごとの分割で作った「<名前>_1.pdf」などを、黙って失う(.bakは1回目の置き換えの分しか残らない)。
  # 以前に「送る」で開いたファイル(ServedPaths)も同じ: このサーバーはログオフまで動き続けるので、前に開いた
  # 「<名前>_1.pdf」を、後で「<名前>.pdf」の保存が置き換えていた。置き換えてよいのは、自動保存(backupCopy)が、
  # 開いたファイル自身へ書くときだけ。
  # 実際に保存したパスは、応答のpathで返す(index.html側は、次の番号をその続きから数える)。
  $neverOverwrite = (Test-SaveCopyPath $pdfPath) -and -not ($wantBackupCopy -and $Script:ServedPaths.Contains($pdfPath))
  if ($neverOverwrite -and [System.IO.File]::Exists($pdfPath)) {
    $mNum = [regex]::Match($pdfPath, '^(?<prefix>.+)_(?<n>\d{1,9})\.pdf$', [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)
    $numWidth = $mNum.Groups['n'].Value.Length
    $freePath = $null
    for ([int64]$k = [int64]$mNum.Groups['n'].Value + 1; $k -le 999999999 -and $k -le [int64]$mNum.Groups['n'].Value + 1000; $k++) {
      $cand = $mNum.Groups['prefix'].Value + "_" + ([string]$k).PadLeft($numWidth, '0') + ".pdf"
      if (-not [System.IO.File]::Exists($cand)) { $freePath = $cand; break }
    }
    if (-not $freePath) { Send-Error $Response 409 "no free number" $Request; return }
    $pdfPath = $freePath
  }

  # 自動保存(開いたファイル自身への上書き)は、開いた時点(または前回の自動保存)と中身が同じときだけ。ほかの人・
  # もう1つの画面・別のソフトが書き換えたあとや、移動・改名のあとに、黙って上書き・作り直しをしない(409)。
  # 値を付けてこない自動保存(古い画面)も、確かめられないので、置き換えない。
  if ($wantBackupCopy -and -not $neverOverwrite) {
    try {
      $unchanged = $expectedHash -and [System.IO.File]::Exists($pdfPath) -and ((Get-PdfFileSha256 $pdfPath) -eq $expectedHash)
    } catch {
      Send-Error $Response 500 $_.Exception.Message $Request; return
    }
    if (-not $unchanged) { Send-Error $Response 409 "file changed" $Request; return }
  }

  $tmpPath = "$pdfPath.tmp-$PID-$([guid]::NewGuid().ToString('N'))"
  try {
    $bakPath = "$pdfPath.bak"
    $backupCopyPath = $null
    $backupCopyCreated = $false
    if ($wantBackupCopy -and -not $neverOverwrite -and [System.IO.File]::Exists($pdfPath)) {
      # 自動保存: 元の内容の控え(ふつうのPDF)。同じ名前がすでにあれば、作らない(最初の状態を守る)。一時ファイル経由で
      # コピーして、最後にMove(既にあれば例外になる=置き換えない)する。控えを作れなかったら、例外のまま外側のcatchへ
      # 進み、元のファイルは置き換えない(控えの無い上書きはしない)。ここまでのチェックで、$pdfPathは必ず".pdf"で終わる。
      $backupCopyPath = $pdfPath.Substring(0, $pdfPath.Length - 4) + "_元のファイル.pdf"
      if (-not [System.IO.File]::Exists($backupCopyPath)) {
        $backupTmp = "$backupCopyPath.tmp-$PID-$([guid]::NewGuid().ToString('N'))"
        try {
          [System.IO.File]::Copy($pdfPath, $backupTmp)
          [System.IO.File]::Move($backupTmp, $backupCopyPath)
          $backupCopyCreated = $true
        } finally {
          if ([System.IO.File]::Exists($backupTmp)) { Remove-Item -LiteralPath $backupTmp -Force -ErrorAction SilentlyContinue }
        }
      }
    } elseif (-not $neverOverwrite -and (Test-Path -LiteralPath $pdfPath -PathType Leaf) -and -not (Test-Path -LiteralPath $bakPath)) {
      Copy-Item -LiteralPath $pdfPath -Destination $bakPath -Force
    }
    [System.IO.File]::WriteAllBytes($tmpPath, $data)
    # 一時ファイル書き込み+アトミックな置き換え -- 書き込み中のクラッシュや
    # ディスクフルでPDFが壊れた状態のまま残らないようにするため。参照実装の
    # server.pyはos.replace()(Windows上ではReplaceFile/MoveFileExによる
    # 真にアトミックな置換)を使っているが、.NET Framework(Windows
    # PowerShell 5.1)にはos.replace()に相当する単一APIがない --
    # [System.IO.File]::Move()は既存の宛先があると例外を投げるだけで
    # 置き換えてくれず、Delete()してからMove()すると、その間に例外
    # (AVによる一時ファイルのロック、権限エラー等)が起きた場合に
    # オリジナルもコピーもどちらも存在しない状態になり得る(削除だけ
    # 成功してMoveが失敗するケース)。File.Replace()は宛先が既存の場合に
    # 限りReplaceFile Win32 APIで真にアトミックに置き換えるので、宛先の
    # 有無で使い分けて常にアトミックな置換になるようにする。
    if (-not $neverOverwrite -and [System.IO.File]::Exists($pdfPath)) {
      # 注意: ここで$nullをそのまま渡すと"パスの形式が無効です"で例外になる --
      # PowerShellがこの[string]引数へのバインド時に$nullを空文字列へ変換
      # してしまい、File.Replace()は(真のnullなら「バックアップ不要」と
      # 解釈するのに)空文字列だと不正なパスとして拒否するため。実機で
      # 再現・特定済み。[NullString]::Valueを使うとPowerShellの$null→
      # 空文字列変換を回避して真のnullを渡せる。
      [System.IO.File]::Replace($tmpPath, $pdfPath, [NullString]::Value)
    } else {
      # ダウンロードボタンが同じフォルダへ保存する"_編集済み"派生パスは、
      # 初回保存時点ではまだ存在しない -- その場合はFile.Replace()が
      # 使えない(宛先の存在を要求する)ので、単純なMove()にフォール
      # バックする(宛先が存在しない場合、Move()自体が同一ボリューム内
      # では単一のリネーム操作としてアトミック)。
      # (番号付きの保存名は、必ずここ: 万一、確認の直後に同じ名前のファイルができていたら、Move()が例外になり、
      # 置き換えずに500で終わる。)
      [System.IO.File]::Move($tmpPath, $pdfPath)
    }
  } catch {
    Remove-Item -LiteralPath $tmpPath -Force -ErrorAction SilentlyContinue
    Send-Error $Response 500 $_.Exception.Message $Request
    return
  }

  $result = @{ ok = $true; path = $pdfPath }
  if ($wantBackupCopy) {
    # 自動保存への知らせ(この応答を見て、控えを作った旨を通知する)。hashは、次の自動保存が比べる値。
    $result.backup = $backupCopyPath; $result.backupCreated = $backupCopyCreated; $result.hash = Get-Sha256Hex $data
  }
  Send-JsonResponse $Response 200 $result $Request
}

# Windows PowerShell 5.1(.NET Framework)ではProcessStartInfo.ArgumentList
# プロパティがそもそも初期化されておらず$nullのまま(.NET Core/5+でのみ
# 自動初期化される)-- .Add()を呼ぶと「null値の式ではメソッドを呼び出せ
# ません」で例外になることを実機で確認済み。open_in_pdf_editor.ps1が
# Start-Process -ArgumentListで既に踏んでいる「配列を渡しても自動では
# クォートされない」問題と根は同じ(このPowerShellバージョンの.NET
# Framework側APIの制約)で、対処法も同じ: 単一の文字列として自前で
# クォートを組み立てる。パスワードに二重引用符やバックスラッシュが
# 含まれる場合でも壊れないよう、Win32の標準的な引数エスケープ規則
# (CommandLineToArgvW/.NET実装が前提とする規則)に従う。
function ConvertTo-QuotedArg([string]$Value) {
  if ($Value -eq "") { return '""' }
  # 閉じクォードの直前に来るバックスラッシュの連続、および二重引用符の
  # 直前に来るバックスラッシュの連続は、それぞれ2倍にしてからエスケープ
  # する必要がある(標準的なMSVC argvパース規則)。
  $escaped = [regex]::Replace($Value, '(\\*)"', '$1$1\"')
  $escaped = [regex]::Replace($escaped, '(\\+)$', '$1$1')
  return '"' + $escaped + '"'
}

# qpdf.exeを一時ファイル経由で呼び出す共通ヘルパー。qpdfはstdin/stdoutでの
# バイト列直接受け渡しに対応していない(--empty以外は実ファイルパスが必要)
# ため、都度一意な名前の入出力一時ファイルを作り、成功・失敗に関わらず
# 必ず両方を後始末する(パスワードを含むPDFの中身をディスクに残さない)。
# $QpdfArgs には入出力ファイルパスを含めないこと -- ここで末尾に追加する。
# 戻り値: (出力バイト列 または $null, エラーメッセージ または $null, 終了コード)
function Invoke-QpdfCrypto([byte[]]$InputBytes, [string[]]$QpdfArgs) {
  $tmpDir = [System.IO.Path]::GetTempPath()
  $suffix = [guid]::NewGuid().ToString("N")
  $inPath = Join-Path $tmpDir "pdf_editor_qpdf_in_$suffix.pdf"
  $outPath = Join-Path $tmpDir "pdf_editor_qpdf_out_$suffix.pdf"
  try {
    [System.IO.File]::WriteAllBytes($inPath, $InputBytes)
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = $QpdfExe
    $allArgs = $QpdfArgs + @($inPath, $outPath)
    $psi.Arguments = (($allArgs | ForEach-Object { ConvertTo-QuotedArg $_ }) -join " ")
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $proc = [System.Diagnostics.Process]::Start($psi)
    # stdout/stderrは同時に非同期で読み始める(ReadToEndAsync) -- 逐次
    # (先にstdoutをReadToEnd()で読み切ってからstderrを読む)だと、qpdfが
    # stdout側のOSパイプバッファが埋まる前にstderr側を埋めてしまった場合、
    # こちらがstdoutの読み切りを待っている間にqpdf自身がstderrへの書き込みで
    # ブロックし、双方が相手を待ち続ける古典的なデッドロックになり得る。
    # 両方を同時に読み進めることでどちらのバッファも埋まらないようにする。
    $stdoutTask = $proc.StandardOutput.ReadToEndAsync()
    $stderrTask = $proc.StandardError.ReadToEndAsync()
    $proc.WaitForExit()
    $null = $stdoutTask.Result
    $stderr = $stderrTask.Result
    # qpdfの終了コード: 0=成功、3=警告付きだが利用可能な出力あり、
    # それ以外(1, 2等)は実際のエラー(パスワード不正など)。
    if ($proc.ExitCode -ne 0 -and $proc.ExitCode -ne 3) {
      return $null, $stderr.Trim(), $proc.ExitCode
    }
    if (-not (Test-Path $outPath -PathType Leaf)) {
      return $null, "qpdf did not produce an output file", $proc.ExitCode
    }
    $outBytes = [System.IO.File]::ReadAllBytes($outPath)
    return $outBytes, $null, $proc.ExitCode
  } finally {
    # Remove-Itemではなく[System.IO.File]::Delete()を使う -- 存在しない
    # パスに対しても例外を投げない(Remove-Itemの-ErrorAction
    # SilentlyContinueと同じ効果を素直なtry/catchだけで得られる)。
    try { [System.IO.File]::Delete($inPath) } catch { }
    try { [System.IO.File]::Delete($outPath) } catch { }
  }
}

function Handle-Decrypt([System.Net.HttpListenerRequest]$Request, [System.Net.HttpListenerResponse]$Response) {
  if ($Request.ContentLength64 -le 0 -or $Request.ContentLength64 -gt 200MB) { Send-Error $Response 400 "invalid content length" $Request; return }

  $reader = New-Object System.IO.StreamReader($Request.InputStream, [System.Text.Encoding]::UTF8)
  $bodyText = $reader.ReadToEnd()
  $reader.Close()

  # Handle-Saveの自分自身のコメント(do_POST/このファイルの441行目付近)と
  # 同じ理由でボディを読み切ってからここで確認する -- 先に403で弾いて
  # ボディを読まずに閉じると、送信側がまだ送っている途中でOSがTCP RSTを
  # 送りかねず、既に書いたはずの403応答自体が消えてしまう場合がある。
  if (-not (Test-FromThisToolsOwnPage $Request)) { Send-Error $Response 403 "forbidden" $Request; return }

  try {
    $body = $bodyText | ConvertFrom-Json
    $data = [Convert]::FromBase64String($body.data)
    # $body.passwordが省略された場合、pdf.js側と同じ「オーナーパスワードのみ
    # (ユーザーパスワードは空文字列)」のケースとして扱う -- 空文字列でも
    # qpdfの--password=は正しく機能する(実機で確認済み)。
    $password = if ($null -ne $body.password) { [string]$body.password } else { "" }
  } catch {
    Send-Error $Response 400 "malformed request" $Request; return
  }
  if (-not (Test-Path $QpdfExe -PathType Leaf)) { Send-Error $Response 500 "qpdf.exe not found" $Request; return }

  $outBytes, $err, $exitCode = Invoke-QpdfCrypto $data @("--password=$password", "--decrypt")
  if ($exitCode -eq 2 -and $err -match "invalid password") { Send-Error $Response 401 "invalid password" $Request; return }
  if ($null -eq $outBytes) { Send-Error $Response 500 $err $Request; return }
  Send-JsonResponse $Response 200 @{ data = [Convert]::ToBase64String($outBytes) } $Request
}

function Handle-Encrypt([System.Net.HttpListenerRequest]$Request, [System.Net.HttpListenerResponse]$Response) {
  if ($Request.ContentLength64 -le 0 -or $Request.ContentLength64 -gt 200MB) { Send-Error $Response 400 "invalid content length" $Request; return }

  $reader = New-Object System.IO.StreamReader($Request.InputStream, [System.Text.Encoding]::UTF8)
  $bodyText = $reader.ReadToEnd()
  $reader.Close()

  # Handle-Decrypt/Handle-Saveと同じ理由(このファイル内の各自のコメント
  # 参照) -- ボディを読み切ってから認証を確認する。
  if (-not (Test-FromThisToolsOwnPage $Request)) { Send-Error $Response 403 "forbidden" $Request; return }

  try {
    $body = $bodyText | ConvertFrom-Json
    $data = [Convert]::FromBase64String($body.data)
    $password = [string]$body.password
  } catch {
    Send-Error $Response 400 "malformed request" $Request; return
  }
  if ([string]::IsNullOrEmpty($password)) { Send-Error $Response 400 "password required" $Request; return }
  if (-not (Test-Path $QpdfExe -PathType Leaf)) { Send-Error $Response 500 "qpdf.exe not found" $Request; return }

  # ユーザー/オーナー両方のパスワードに同じ値を使う(ツール側UIも
  # パスワード1つだけ入力させる単純な仕様のため)、256bit AES固定。
  #
  # --user-password=/--owner-password=/--bits=(qpdf 11.7.0以降、フラグ形式)
  # を使う -- 従来の位置引数形式(--encrypt user-password owner-password
  # key-length --)だと、パスワードがハイフンで始まる場合にqpdf自身のCLI
  # パーサーがそれを新しいオプションの開始と誤認識し、"unrecognized
  # argument"で失敗する(実機のqpdf.exeで再現確認済み)。ConvertTo-QuotedArg
  # によるシェル引用符付けは1つの引数として正しく渡すだけで、qpdf自身が
  # その引数の中身をどう解釈するかまでは変えられないため、Handle-Decrypt
  # が使っている`--password=$password`と同じ「1トークンに値を埋め込む」
  # 形式に揃えて回避する。
  $outBytes, $err, $exitCode = Invoke-QpdfCrypto $data @("--encrypt", "--user-password=$password", "--owner-password=$password", "--bits=256", "--")
  if ($null -eq $outBytes) { Send-Error $Response 500 $err $Request; return }
  Send-JsonResponse $Response 200 @{ data = [Convert]::ToBase64String($outBytes) } $Request
}

function Handle-StaticFile([System.Net.HttpListenerRequest]$Request, [System.Net.HttpListenerResponse]$Response) {
  $relPath = [Uri]::UnescapeDataString($Request.Url.AbsolutePath.TrimStart('/'))
  if ([string]::IsNullOrEmpty($relPath)) { $relPath = "index.html" }
  $fullPath = Join-Path $ToolDir $relPath
  # ディレクトリトラバーサル対策 -- 解決後のパスが必ずToolDir配下にあることを確認。
  # $resolvedRootの末尾に必ず区切り文字を付けてからStartsWithする -- 付けないと
  # 「文字列としてToolDirを前方一致するだけの兄弟フォルダ/ファイル」(例:
  # 「開発用ソース」に対する「開発用ソース_backup」)も配下と誤判定してしまう。
  $resolvedFull = [System.IO.Path]::GetFullPath($fullPath)
  $resolvedRoot = [System.IO.Path]::GetFullPath($ToolDir)
  if (-not $resolvedRoot.EndsWith([System.IO.Path]::DirectorySeparatorChar)) {
    $resolvedRoot += [System.IO.Path]::DirectorySeparatorChar
  }
  if (-not $resolvedFull.StartsWith($resolvedRoot, [StringComparison]::OrdinalIgnoreCase)) {
    Send-Error $Response 403 "forbidden" $Request; return
  }
  if (-not (Test-Path $resolvedFull -PathType Leaf)) { Send-Error $Response 404 "not found" $Request; return }

  $ext = [System.IO.Path]::GetExtension($resolvedFull).ToLower()
  $contentType = switch ($ext) {
    ".html" { "text/html; charset=utf-8" }
    ".js"   { "text/javascript; charset=utf-8" }
    ".css"  { "text/css; charset=utf-8" }
    ".bin"  { "application/octet-stream" }
    ".ico"  { "image/x-icon" }
    default { "application/octet-stream" }
  }
  # ブラウザのキャッシュ対応(v1.0.9): ファイルの更新日時+大きさから目印(ETag)を作り、
  # 「Cache-Control: no-cache」(=使う前に必ず確認する)と一緒に返す。ブラウザは次回、
  # 目印を添えて問い合わせ(If-None-Match)、変わっていなければ本文なしの304で済む。
  # 約15MBのindex.htmlを、起動のたびに受け取り直す約1.1秒が不要になる。ファイルが
  # 入れ替わる(自動更新)と目印が変わるので、新しい版は必ず取り直される(古い版が
  # 使われ続けることはない)。
  # 目印は、本文を読む「前」に作る: 逆(読んだ後に作る)だと、読んだ直後にファイルが
  # 入れ替わったとき、古い本文に新しい目印が付き、次回から古い本文が使われ続ける。
  $fileInfo = New-Object System.IO.FileInfo($resolvedFull)
  $etag = '"' + $fileInfo.LastWriteTimeUtc.Ticks.ToString("x") + "-" + $fileInfo.Length.ToString("x") + '"'
  $Response.AddHeader("ETag", $etag)
  $Response.AddHeader("Cache-Control", "no-cache")
  $clientTags = $Request.Headers["If-None-Match"]
  if ($clientTags) {
    foreach ($tag in ($clientTags -split ",")) {
      $tag = $tag.Trim()
      if ($tag.StartsWith("W/")) { $tag = $tag.Substring(2) }
      if ($tag -eq "*" -or $tag -eq $etag) {
        $Response.StatusCode = 304
        $Response.OutputStream.Close()
        return
      }
    }
  }
  $Response.StatusCode = 200
  $Response.ContentType = $contentType
  # HEADはヘッダーのみを返す(本文を書かない) -- HttpListenerResponseは
  # リクエストメソッドを見て自動で本文を抑制したりはしないため、ここで
  # 明示的に分岐する必要がある。抑制しないと、HEADで問い合わせたクライアント
  # (open_in_pdf_editor.ps1の起動待ちポーリング等)が応答をハングしたように
  # 誤認する。HEADは約15MBの本文を読む必要が無いので、大きさだけ伝える。
  if ($Request.HttpMethod -eq "HEAD") {
    $Response.ContentLength64 = $fileInfo.Length
    $Response.OutputStream.Close()
    return
  }
  $bytes = [System.IO.File]::ReadAllBytes($resolvedFull)
  $Response.ContentLength64 = $bytes.Length
  $Response.OutputStream.Write($bytes, 0, $bytes.Length)
  $Response.OutputStream.Close()
}

# ----------------------------------------------------------------------
# メインループ
# ----------------------------------------------------------------------
Add-Type -AssemblyName System.Web

$listener = New-Object System.Net.HttpListener
$prefix = "http://127.0.0.1:$Port/"
$listener.Prefixes.Add($prefix)
try {
  $listener.Start()
} catch [System.Net.HttpListenerException] {
  # ErrorCode 183 (ERROR_ALREADY_EXISTS) = 既に別プロセスが同じURLプレフィックス
  # を登録済み -- 以前の「送る」起動が生きているということなので、Python版の
  # ReusableTCPServer(WinError 10048チェック)と同じ考え方で、この「想定内の
  # 1パターンだけ」を静かに終了させる。実機で`$_.Exception.ErrorCode`を
  # 確認して183であることを検証済み(Python版のWSAEADDRINUSE=10048とは
  # 別の値 -- HttpListenerはソケットではなくHTTP.SYS経由のため)。
  if ($_.Exception.ErrorCode -eq 183) {
    exit 0
  }
  # それ以外は本当に想定外の失敗(URL ACL不足、無効なプレフィックス等) --
  # server.pyが「この1パターン以外は再送出して見えるダイアログを出す」の
  # と同じ理由で、静かに諦めず利用者に伝える。
  $shell = New-Object -ComObject WScript.Shell
  $shell.Popup("橋渡しサーバーの起動に失敗しました。`n`n" + $_.Exception.Message, 0, "PDF Editor Tool", 16) | Out-Null
  exit 1
} catch {
  $shell = New-Object -ComObject WScript.Shell
  $shell.Popup("橋渡しサーバーの起動に失敗しました。`n`n" + $_.Exception.Message, 0, "PDF Editor Tool", 16) | Out-Null
  exit 1
}

try {
  while ($listener.IsListening) {
    $context = $listener.GetContext()
    $request = $context.Request
    $response = $context.Response
    try {
      $path = $request.Url.AbsolutePath
      if ($request.HttpMethod -eq "GET" -and $path -eq "/__load") {
        if (-not (Test-FromThisToolsOwnPage $request)) { Send-Error $response 403 "forbidden" $request } else { Handle-Load $request $response }
      } elseif ($request.HttpMethod -eq "GET" -and $path -eq "/__font") {
        if (-not (Test-FromThisToolsOwnPage $request)) { Send-Error $response 403 "forbidden" $request } else { Handle-Font $request $response }
      } elseif ($request.HttpMethod -eq "POST" -and $path -eq "/__save") {
        Handle-Save $request $response
      } elseif ($request.HttpMethod -eq "POST" -and $path -eq "/__decrypt") {
        Handle-Decrypt $request $response
      } elseif ($request.HttpMethod -eq "POST" -and $path -eq "/__encrypt") {
        Handle-Encrypt $request $response
      } elseif ($request.HttpMethod -eq "GET" -or $request.HttpMethod -eq "HEAD") {
        # HEADは、open_in_pdf_editor.ps1(旧vbs)がサーバーの起動完了を確認する
        # ためだけに使う -- 本文を丸ごと転送せずに済ませる意図なので、
        # Handle-StaticFile側でも本文の書き込みを省略する必要がある。
        Handle-StaticFile $request $response
      } else {
        Send-Error $response 404 "not found" $request
      }
    } catch {
      try { Send-Error $response 500 $_.Exception.Message $request } catch { }
    }
  }
} finally {
  $listener.Stop()
  $listener.Close()
}
