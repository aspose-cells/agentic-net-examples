using System;
using System.Drawing;
using Aspose.Cells;

namespace HyperlinkThemeColorRetriever
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: HyperlinkThemeColorRetriever <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            // Verify that the file exists
            if (!System.IO.File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Retrieve the Hyperlink theme color using the ThemeColorType enum
                // ThemeColorType.Hyperlink corresponds to the theme color used for hyperlinks
                Color hyperlinkThemeColor = workbook.GetThemeColor(ThemeColorType.Hyperlink);

                // Output the RGB components
                Console.WriteLine("Hyperlink Theme Color (RGB):");
                Console.WriteLine($"Red   : {hyperlinkThemeColor.R}");
                Console.WriteLine($"Green : {hyperlinkThemeColor.G}");
                Console.WriteLine($"Blue  : {hyperlinkThemeColor.B}");

                // Also display the full hexadecimal representation for convenience
                string hex = $"#{hyperlinkThemeColor.R:X2}{hyperlinkThemeColor.G:X2}{hyperlinkThemeColor.B:X2}";
                Console.WriteLine($"Hex   : {hex}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }
    }
}