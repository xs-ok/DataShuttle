param(
    [string]$BinDir = (Join-Path $PSScriptRoot '..\src\DataShuttle\bin\Release\net48')
)

$ErrorActionPreference = 'Stop'
$bin = (Resolve-Path $BinDir).Path
$dll = Join-Path $bin 'DataShuttle.dll'
foreach ($name in @('OFFICE.DLL', 'Microsoft.Office.Interop.Word.dll', 'Microsoft.Office.Interop.Excel.dll', 'DataShuttle.dll')) {
    [void][Reflection.Assembly]::LoadFrom((Join-Path $bin $name))
}

$source = @'
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

public static class DataShuttleHoverProbe
{
    [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr hwnd);
    [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr hwnd, IntPtr hdc);
    [DllImport("gdi32.dll")] private static extern uint GetPixel(IntPtr hdc, int x, int y);

    private static uint Pixel(Control c, int x, int y)
    {
        IntPtr dc = GetDC(c.Handle);
        uint value = GetPixel(dc, x, y);
        ReleaseDC(c.Handle, dc);
        return value;
    }

    private static void Move(Control c, int x, int y)
    {
        c.GetType().GetMethod("OnMouseMove", BindingFlags.Instance | BindingFlags.NonPublic)
            .Invoke(c, new object[] { new MouseEventArgs(MouseButtons.None, 0, x, y, 0) });
        Application.DoEvents();
    }

    private static void Pump()
    {
        for (int i = 0; i < 12; i++) { Application.DoEvents(); System.Threading.Thread.Sleep(15); }
    }

    public static string Run()
    {
        var form = new Form
        {
            ShowInTaskbar = false,
            StartPosition = FormStartPosition.Manual,
            Location = new Point(40, 40),
            ClientSize = new Size(630, 250)
        };
        var data = new DataShuttle.UI.DataListBox { Size = new Size(303, 220), Location = new Point(0, 0) };
        form.Controls.Add(data);
        var item = new DataShuttle.DataItem
        {
            Id = "hover-data", Name = "数量", Value = "2",
            FixedColorArgb = Color.FromArgb(192, 18, 52).ToArgb()
        };
        data.SetItems(new List<DataShuttle.DataItem> { item },
            new Dictionary<string, int> { { "hover-data", 1 } },
            new Dictionary<string, Color> { { "hover-data", Color.Black } }, "");

        var history = new DataShuttle.UI.HistoryListBox { Size = new Size(303, 220), Location = new Point(310, 0) };
        form.Controls.Add(history);
        var record = new DataShuttle.UpdateRecord
        {
            Id = "hover-record", Time = DateTime.Now, WorkbookName = "book.xlsx",
            SheetName = "引用数据", IsImport = true, ReferencesUpdated = 3
        };
        record.Changes.Add(new DataShuttle.ChangeRecord { DataId = "a", Name = "数量", Kind = "added", OldValue = "", NewValue = "2" });
        record.Changes.Add(new DataShuttle.ChangeRecord { DataId = "b", Name = "单价", Kind = "changed", OldValue = "11", NewValue = "12" });
        history.SetRecords(new List<DataShuttle.UpdateRecord> { record });

        form.Show();
        Pump();
        uint dataNormal = Pixel(data, 80, 55);
        uint historyNormal = Pixel(history, 280, 100);

        Move(data, 60, 30);
        uint dataHover = Pixel(data, 80, 55);
        Move(data, 60, 160);
        uint dataRestored = Pixel(data, 80, 55);

        Move(history, 60, 100);
        uint historyHover = Pixel(history, 280, 100);
        Move(history, 60, 30);
        uint historyRestored = Pixel(history, 280, 100);

        form.Close();
        form.Dispose();
        if (dataHover == dataNormal) return string.Format("FAIL data row did not repaint on hover ({0:X6} -> {1:X6})", dataNormal, dataHover);
        if (dataRestored != dataNormal) return string.Format("FAIL data row did not restore after hover left ({0:X6} -> {1:X6})", dataNormal, dataRestored);
        if (historyHover == historyNormal) return string.Format("FAIL history row did not repaint on hover ({0:X6} -> {1:X6})", historyNormal, historyHover);
        if (historyRestored != historyNormal) return string.Format("FAIL history row did not restore after hover left ({0:X6} -> {1:X6})", historyNormal, historyRestored);
        return "PASS data and history hover repaint synchronously and restore";
    }
}
'@
Add-Type -ReferencedAssemblies @($dll, 'System.Windows.Forms.dll', 'System.Drawing.dll') -TypeDefinition $source
$result = [DataShuttleHoverProbe]::Run()
Write-Host $result
if ($result -like 'PASS*') { exit 0 }
exit 1
