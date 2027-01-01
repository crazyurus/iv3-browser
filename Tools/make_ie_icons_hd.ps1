Add-Type -AssemblyName System.Drawing
Add-Type @'
using System;
using System.Runtime.InteropServices;
public class IeIconExtractHd {
  [DllImport("user32.dll", CharSet=CharSet.Unicode)]
  public static extern uint PrivateExtractIconsW(string file, int index, int cx, int cy, IntPtr[] phicon, uint[] piconid, uint nIcons, uint flags);
  [DllImport("shell32.dll", CharSet=CharSet.Unicode)]
  public static extern uint ExtractIconExW(string file, int index, IntPtr[] large, IntPtr[] small, uint count);
  [DllImport("user32.dll")]
  public static extern bool DestroyIcon(IntPtr handle);
}
'@

$dll = Join-Path $env:WINDIR 'SysWOW64\ieframe.dll'
$size = 32
$dirs = @(
  'C:\Users\crazy\Downloads\IV3Demo\Assets\Icons',
  'C:\Users\crazy\Downloads\IV3Demo\Bin\Icons'
)

function Convert-ToIconBytes {
  param([IntPtr]$IconHandle, [int]$Size, [bool]$FlipX)

  $sourceIcon = [Drawing.Icon]::FromHandle($IconHandle)
  $sourceBmp = $sourceIcon.ToBitmap()
  $bmp = New-Object Drawing.Bitmap $Size, $Size, ([Drawing.Imaging.PixelFormat]::Format32bppArgb)
  $g = [Drawing.Graphics]::FromImage($bmp)
  $g.Clear([Drawing.Color]::Transparent)
  $g.InterpolationMode = [Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
  $g.PixelOffsetMode = [Drawing.Drawing2D.PixelOffsetMode]::HighQuality
  $g.SmoothingMode = [Drawing.Drawing2D.SmoothingMode]::HighQuality
  $g.DrawImage($sourceBmp, 0, 0, $Size, $Size)
  $g.Dispose()
  $sourceBmp.Dispose()

  if ($FlipX) { $bmp.RotateFlip([Drawing.RotateFlipType]::RotateNoneFlipX) }

  $rect = New-Object Drawing.Rectangle 0, 0, $Size, $Size
  $data = $bmp.LockBits($rect, [Drawing.Imaging.ImageLockMode]::ReadOnly, [Drawing.Imaging.PixelFormat]::Format32bppArgb)
  $stride = $data.Stride
  $raw = New-Object byte[] ($stride * $Size)
  [Runtime.InteropServices.Marshal]::Copy($data.Scan0, $raw, 0, $raw.Length)
  $bmp.UnlockBits($data)

  $xor = New-Object byte[] ($Size * $Size * 4)
  for ($y = 0; $y -lt $Size; $y++) {
    [Array]::Copy($raw, ($Size - 1 - $y) * $stride, $xor, $y * $Size * 4, $Size * 4)
  }

  $maskRowSize = [int]([Math]::Ceiling($Size / 8.0))
  $maskRowSize = ($maskRowSize + 3) -band (-bnot 3)
  $and = New-Object byte[] ($maskRowSize * $Size)
  for ($y = 0; $y -lt $Size; $y++) {
    for ($x = 0; $x -lt $Size; $x++) {
      $alpha = $xor[($y * $Size + $x) * 4 + 3]
      if ($alpha -lt 128) {
        $byteIndex = $y * $maskRowSize + [Math]::Floor($x / 8)
        $and[$byteIndex] = $and[$byteIndex] -bor ([byte](0x80 -shr ($x % 8)))
      }
    }
  }

  $imageSize = 40 + $xor.Length + $and.Length
  $ms = New-Object IO.MemoryStream
  $w = New-Object IO.BinaryWriter($ms)
  $w.Write([uint16]0)
  $w.Write([uint16]1)
  $w.Write([uint16]1)
  $w.Write([byte]$Size)
  $w.Write([byte]$Size)
  $w.Write([byte]0)
  $w.Write([byte]0)
  $w.Write([uint16]1)
  $w.Write([uint16]32)
  $w.Write([uint32]$imageSize)
  $w.Write([uint32]22)
  $w.Write([uint32]40)
  $w.Write([int32]$Size)
  $w.Write([int32]($Size * 2))
  $w.Write([uint16]1)
  $w.Write([uint16]32)
  $w.Write([uint32]0)
  $w.Write([uint32]($xor.Length + $and.Length))
  $w.Write([int32]0)
  $w.Write([int32]0)
  $w.Write([uint32]0)
  $w.Write([uint32]0)
  $w.Write($xor)
  $w.Write($and)
  $w.Flush()
  $bytes = $ms.ToArray()
  $w.Close()
  $ms.Close()
  $bmp.Dispose()
  return $bytes
}

function Save-HdIeIcon {
  param([int]$Index, [string]$Path, [bool]$FlipX)

  $handle = [IntPtr]::Zero
  $handles = New-Object IntPtr[] 1
  $ids = New-Object uint32[] 1
  $count = [IeIconExtractHd]::PrivateExtractIconsW($dll, $Index, 48, 48, $handles, $ids, 1, 0)
  if ($count -gt 0 -and $handles[0] -ne [IntPtr]::Zero) {
    $handle = $handles[0]
  } else {
    $large = New-Object IntPtr[] 1
    $small = New-Object IntPtr[] 1
    [void][IeIconExtractHd]::ExtractIconExW($dll, $Index, $large, $small, 1)
    if ($large[0] -ne [IntPtr]::Zero) { $handle = $large[0] } elseif ($small[0] -ne [IntPtr]::Zero) { $handle = $small[0] }
  }

  if ($handle -eq [IntPtr]::Zero) { throw "Icon index $Index not found" }
  try {
    $bytes = Convert-ToIconBytes -IconHandle $handle -Size $size -FlipX $FlipX
    [IO.File]::WriteAllBytes($Path, $bytes)
  } finally {
    [void][IeIconExtractHd]::DestroyIcon($handle)
  }
}

$map = [ordered]@{
  'ie-back.ico'    = @(42, $true)
  'ie-forward.ico' = @(42, $false)
  'ie-stop.ico'    = @(38, $false)
  'ie-refresh.ico' = @(46, $false)
  'ie-home.ico'    = @(0, $false)
  'ie-search.ico'  = @(60, $false)
}

foreach ($dir in $dirs) {
  New-Item -ItemType Directory -Force -Path $dir | Out-Null
  foreach ($name in $map.Keys) {
    $v = $map[$name]
    Save-HdIeIcon -Index $v[0] -Path (Join-Path $dir $name) -FlipX $v[1]
    Write-Output "$dir\$name"
  }
}
