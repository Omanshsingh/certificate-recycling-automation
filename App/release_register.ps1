# Run in a short-lived Windows PowerShell STA. Never launch or quit Excel.
$ErrorActionPreference = 'Stop'
$targetPath = [IO.Path]::GetFullPath($env:COD_REGISTER_FILE)
function Find-Register {
    try {
        $application = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
        foreach ($candidate in $application.Workbooks) {
            if ($candidate.FullName -ieq $targetPath) { return $candidate }
        }
    } catch {}
    # GetActiveObject can return another Excel instance. Look up the existing
    # file moniker without binding to (and potentially opening) a document.
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
public static class RunningRegister {
    [DllImport("ole32.dll")] static extern int GetRunningObjectTable(int reserved, out IRunningObjectTable table);
    [DllImport("ole32.dll", CharSet=CharSet.Unicode)] static extern int CreateFileMoniker(string path, out IMoniker file);
    public static object Find(string path) {
        IRunningObjectTable table;
        IMoniker file;
        object book;
        if (GetRunningObjectTable(0, out table) != 0 || CreateFileMoniker(path, out file) != 0) return null;
        return table.GetObject(file, out book) == 0 ? book : null;
    }
}
'@
    return [RunningRegister]::Find($targetPath)
}

try {
    $book = Find-Register
    if ($null -eq $book -or $book.FullName -ine $targetPath) { exit 3 }
    $excel = $book.Application
    if ($excel.Name -ne 'Microsoft Excel' -or !$excel.Ready -or !$excel.Interactive) { exit 4 }
    if ($book.ReadOnly) { exit 5 }
    if (!$book.Saved) {
        try { [IO.File]::Copy($targetPath, $env:COD_REGISTER_BACKUP, $false) } catch { exit 8 }
        try { $book.Save() } catch { exit 6 }
    }
    if (!$book.Saved -or $book.FullName -ine $targetPath -or ![IO.File]::Exists($targetPath)) { exit 6 }
    $book.Close($true)
    foreach ($candidate in $excel.Workbooks) {
        if ($candidate.FullName -ieq $targetPath) { exit 7 }
    }
    exit 0
} catch { exit 4 }
