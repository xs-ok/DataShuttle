using System;
using System.Drawing;
using System.IO;
using System.Reflection;

namespace DataShuttle.UI
{
    /// <summary>Loads the embedded product logo without depending on files beside the DLL.</summary>
    internal static class BrandAssets
    {
        private const string LogoResource = "DataShuttle.UI.Logo.datashuttle-logo.png";
        private static bool _attempted;
        private static Bitmap _logo;

        public static Bitmap Logo
        {
            get
            {
                if (!_attempted)
                {
                    _attempted = true;
                    try
                    {
                        using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(LogoResource))
                        {
                            if (stream != null)
                            {
                                using (var image = Image.FromStream(stream))
                                    _logo = new Bitmap(image);
                            }
                        }
                    }
                    catch { _logo = null; }
                }
                return _logo;
            }
        }
    }
}
