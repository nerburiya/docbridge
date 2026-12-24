# 쪽 수를 세고 PDF로 저장한다. Word: pages.ps1 x <docx 폴더> w   한글: pages.ps1 <hwp 폴더> <출력 폴더> h (절대 경로)
param($real,$out,[string]$kind)
if($kind -eq "w"){$w=New-Object -ComObject Word.Application;$w.DisplayAlerts=0
 try{foreach($f in Get-ChildItem $out -Filter *.docx){$x=$w.Documents.Open($f.FullName,$false,$true);"W $($f.BaseName) $($x.ComputeStatistics(2))";$x.SaveAs([ref]($f.FullName -replace '\.docx$','-w.pdf'),[ref]17);$x.Close($false)}}finally{$w.Quit()}}
else{$h=New-Object -ComObject HWPFrame.HwpObject
 try{foreach($f in Get-ChildItem $real | ?{$_.Extension -match 'hwp'}){[void]$h.Open($f.FullName,"","forceopen:true");"H $($f.Name) $($h.PageCount)";[void]$h.SaveAs("$out\$($f.Name -replace '\.','_')-h.pdf","PDF","")}}finally{$h.Clear(1);$h.Quit()}}
