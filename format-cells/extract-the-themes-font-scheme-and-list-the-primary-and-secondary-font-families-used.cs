// Title: C# – Extract primary (major) and secondary (minor) font families from an Excel workbook’s theme using Aspose.Cells
// Common Searches: how to read majorFont and minorFont from an Excel theme file in C# | Aspose.Cells retrieve font scheme from .xlsx package | C# extract primary font family from xl/theme/theme1.xml | read Excel theme XML to get secondary (minor) font using ZipArchive | sample code to get Excel workbook theme fonts with Aspose.Cells
// Tags: extract excel theme fonts with Aspose.Cells | read theme1.xml font scheme using C# | parse xl/theme/theme1.xml for majorFont minorFont | retrieve primary and secondary font families from .xlsx | Aspose.Cells workbook theme font extraction example

using System;
using System.IO;
using System.IO.Compression;
using System.Xml.Linq;
using Aspose.Cells;

namespace ThemeFontExtractor
{
    // The example validates the input path, loads the workbook with Aspose.Cells, opens the .xlsx file as a zip archive, reads the xl/theme/theme1.xml part, navigates to the majorFont and minorFont elements in the fontScheme, extracts the latin typeface attribute for each, and prints the primary (major) and secondary (minor) font family names.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ThemeFontExtractor <path-to-xlsx-file>");
                return;
            }

            string filePath = args[0];

            // Verify that the file exists
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: File not found - {filePath}");
                return;
            }

            try
            {
                // Load the workbook (required by Aspose.Cells, even if we read the theme via the package)
                Workbook workbook = new Workbook(filePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while loading the workbook:");
                Console.WriteLine(ex.Message);
                return;
            }

            // Extract theme fonts from the underlying package
            (string primaryFont, string secondaryFont) = ExtractThemeFonts(filePath);

            Console.WriteLine("Theme Font Scheme:");
            Console.WriteLine($"  Primary (Major) Font   : {primaryFont}");
            Console.WriteLine($"  Secondary (Minor) Font : {secondaryFont}");
        }

        private static (string primaryFont, string secondaryFont) ExtractThemeFonts(string xlsxPath)
        {
            const string themePartPath = "xl/theme/theme1.xml";

            try
            {
                using (FileStream fs = new FileStream(xlsxPath, FileMode.Open, FileAccess.Read))
                using (ZipArchive archive = new ZipArchive(fs, ZipArchiveMode.Read, false))
                {
                    ZipArchiveEntry entry = archive.GetEntry(themePartPath);
                    if (entry == null)
                    {
                        // No theme part found; return empty strings
                        return (string.Empty, string.Empty);
                    }

                    using (Stream stream = entry.Open())
                    {
                        XDocument themeDoc = XDocument.Load(stream);
                        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";

                        // Navigate to majorFont and minorFont elements
                        XElement majorFontElem = themeDoc.Root?
                            .Element(a + "themeElements")?
                            .Element(a + "fontScheme")?
                            .Element(a + "majorFont");

                        XElement minorFontElem = themeDoc.Root?
                            .Element(a + "themeElements")?
                            .Element(a + "fontScheme")?
                            .Element(a + "minorFont");

                        // Extract the latin typeface attribute; fallback to empty string if not present
                        string primary = majorFontElem?.Element(a + "latin")?.Attribute("typeface")?.Value ?? string.Empty;
                        string secondary = minorFontElem?.Element(a + "latin")?.Attribute("typeface")?.Value ?? string.Empty;

                        return (primary, secondary);
                    }
                }
            }
            catch (Exception ex)
            {
                // If any error occurs while reading the theme, return empty strings and log the issue
                Console.WriteLine("Warning: Unable to extract theme fonts. " + ex.Message);
                return (string.Empty, string.Empty);
            }
        }
    }
}
