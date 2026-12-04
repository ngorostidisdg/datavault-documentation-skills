# Replaces each [[ATTACH:<row>]] placeholder of a .docx with the given file embedded as an icon (OLE package).
# -Attachments "13=C:\path\DEPLOYMENT_CDM-1.sql;14=C:\path\VALIDATION_CDM-1.sql"
param(
    [Parameter(Mandatory = $true)][string]$Docx,
    [Parameter(Mandatory = $true)][string]$Attachments
)
$ErrorActionPreference = 'Stop'
$missing = [System.Reflection.Missing]::Value
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    $doc = $word.Documents.Open($Docx)
    foreach ($item in $Attachments.Split(';')) {
        $row, $file = $item.Split('=', 2)
        $range = $doc.Content
        if (-not $range.Find.Execute("[[ATTACH:$row]]")) { throw "Placeholder [[ATTACH:$row]] not found" }
        $range.Text = ''
        $label = [System.IO.Path]::GetFileName($file)
        # ClassType Package + DisplayAsIcon: the cell shows an icon with the file name; double click opens the script
        $null = $doc.InlineShapes.AddOLEObject('Package', $file, $false, $true, $missing, $missing, $label, $range)
        Write-Output "Attached $label"
    }
    Write-Output "Attachments in document: $($doc.InlineShapes.Count)"
    $doc.Save()
    $doc.Close()
} finally {
    $word.Quit()
}
