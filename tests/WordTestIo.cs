using Word = Microsoft.Office.Interop.Word;

/// <summary>
/// Small C# bridge used by the PowerShell smoke test. Windows PowerShell's late
/// binder gets confused by Word's optional ref parameters after the PIA is loaded;
/// compiled interop calls pass the optional arguments correctly.
/// </summary>
public static class WordTestIo
{
    public static void SaveAs2(object document, string path)
    {
        ((Word.Document)document).SaveAs2(path);
    }

    public static void Save(object document)
    {
        ((Word.Document)document).Save();
    }

    public static void Close(object document, int saveChanges)
    {
        ((Word.Document)document).Close(saveChanges);
    }

    public static object Open(object application, string path)
    {
        return ((Word.Application)application).Documents.Open(path);
    }

    public static void SetCompatibilityMode(object document, int mode)
    {
        ((Word.Document)document).SetCompatibilityMode(mode);
    }
}
