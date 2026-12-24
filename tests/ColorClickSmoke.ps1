param(
    [string]$BinDir = (Join-Path $PSScriptRoot '..\src\DataShuttle\bin\Release\net48')
)

$ErrorActionPreference = 'Stop'
$bin = (Resolve-Path $BinDir).Path
$dll = Join-Path $bin 'DataShuttle.dll'
[void][Reflection.Assembly]::LoadFrom((Join-Path $bin 'OFFICE.DLL'))
[void][Reflection.Assembly]::LoadFrom((Join-Path $bin 'Microsoft.Office.Interop.Word.dll'))
[void][Reflection.Assembly]::LoadFrom((Join-Path $bin 'Microsoft.Office.Interop.Excel.dll'))
[void][Reflection.Assembly]::LoadFrom($dll)

$source = @'
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Reflection;
using System.Windows.Forms;

public static class DataShuttleColorClickProbe
{
    private static object Invoke(DataShuttle.UI.DataListBox list, string name, MouseEventArgs e)
    {
        var flags = BindingFlags.Instance | BindingFlags.NonPublic;
        return typeof(DataShuttle.UI.DataListBox).GetMethod(name, flags).Invoke(list, new object[] { e });
    }

    public static string Run()
    {
        var list = new DataShuttle.UI.DataListBox();
        list.Size = new Size(303, 80);
        list.CreateControl();
        var item = new DataShuttle.DataItem
        {
            Id = "color-click-test",
            Name = "数量",
            Value = "2",
            FixedColorArgb = Color.FromArgb(192, 18, 52).ToArgb()
        };
        list.SetItems(new List<DataShuttle.DataItem> { item },
            new Dictionary<string, int> { { "color-click-test", 1 } },
            new Dictionary<string, Color> { { "color-click-test", Color.Blue } }, "");
        int applyCount = 0;
        Color? applied = null;
        list.ColorApplyRequested += (s, e) => { applyCount++; applied = e.Color; };
        list.ColorPickerRequested += (s, e) => { };
        var ev = new MouseEventArgs(MouseButtons.Left, 1, 280, 35, 0);
        Invoke(list, "OnMouseDown", ev);
        Invoke(list, "OnMouseDoubleClick", ev);  // the user opens the picker once
        var watch = System.Diagnostics.Stopwatch.StartNew();
        while (watch.ElapsedMilliseconds < 1700)
        {
            Application.DoEvents();
            System.Threading.Thread.Sleep(25);
        }
        Invoke(list, "OnMouseDown", ev);
        Invoke(list, "OnMouseClick", ev);        // later single click must not be suppressed
        watch.Restart();
        while (watch.ElapsedMilliseconds < 1200 && applyCount == 0)
        {
            Application.DoEvents();
            System.Threading.Thread.Sleep(10);
        }
        long clickMs = watch.ElapsedMilliseconds;
        string result = applyCount + "|" + (applied.HasValue ? applied.Value.ToArgb().ToString() : "none") + "|" + clickMs;
        list.Dispose();
        return result;
    }
}
'@
Add-Type -ReferencedAssemblies @($dll, 'System.Windows.Forms.dll', 'System.Drawing.dll') -TypeDefinition $source
$expected = '1|' + [System.Drawing.Color]::FromArgb(192, 18, 52).ToArgb()
$actual = [DataShuttleColorClickProbe]::Run()
$parts = $actual.Split('|')
if ($parts[0] -eq '1' -and $parts[1] -eq $expected.Split('|')[1] -and [int]$parts[2] -le 600) {
    Write-Host "PASS  single click applies the remembered fixed colour after the palette was used within $($parts[2]) ms"
    exit 0
}
Write-Host "FAIL  color click probe expected=$expected actual=$actual"
exit 1
