$ErrorActionPreference = 'Stop'
$source = 'D:\ZK_vening\实习\陈婉莹-ai应用开发.doc'
$output = 'D:\ZK_vening\大四\毕设\ZKU-xRAG\resume_source.docx'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    $doc = $word.Documents.Open($source, $false, $true)
    $doc.SaveAs([ref]$output, [ref]16)
    $doc.Close()
}
finally {
    $word.Quit()
}
