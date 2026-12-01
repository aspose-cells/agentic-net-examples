// Title: Merge Excel theme palettes from two workbooks, giving primary workbook colors priority, with Aspose.Cells for .NET
// Common Searches: how to merge theme colors from two Excel files using Aspose.Cells C# | Aspose.Cells set theme color when primary workbook color is transparent | C# combine Excel theme palettes with primary workbook precedence | copy theme palette between workbooks using Aspose.Cells .NET | apply secondary workbook theme colors as fallback in Aspose.Cells
// Tags: merge excel theme palette Aspose.Cells | setthemecolor method Aspose.Cells | themecolortype enumeration C# | primary workbook theme precedence | fallback to secondary theme color when primary transparent

using System;
using System.Drawing;
using Aspose.Cells;

namespace ThemePaletteMerger
{
    // Merges the theme palettes of two Excel workbooks using Aspose.Cells for .NET, preserving the primary workbook's colors unless they are fully transparent, and saves the result to a new file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: ThemePaletteMerger.exe <primary.xlsx> <secondary.xlsx> <output.xlsx>");
                return;
            }

            string primaryPath = args[0];
            string secondaryPath = args[1];
            string outputPath = args[2];

            try
            {
                // Load the two source workbooks
                Workbook primaryWb = new Workbook(primaryPath);
                Workbook secondaryWb = new Workbook(secondaryPath);

                // We'll merge the theme into the primary workbook (it already contains its worksheets)
                // If you need a completely new workbook, uncomment the following line and copy sheets as required:
                // Workbook mergedWb = new Workbook();
                // mergedWb.Worksheets.AddCopy(primaryWb.Worksheets[0]); // example of copying sheets
                Workbook mergedWb = primaryWb; // using primary as the base

                // Iterate over all ThemeColorType values (12 standard theme slots)
                foreach (ThemeColorType type in Enum.GetValues(typeof(ThemeColorType)))
                {
                    // Retrieve the theme color from each workbook
                    Color primaryColor = primaryWb.GetThemeColor(type);
                    Color secondaryColor = secondaryWb.GetThemeColor(type);

                    // Decide which color to keep.
                    // Primary workbook colors have precedence.
                    // If the primary color is completely transparent (ARGB == 0) we fall back to secondary.
                    Color finalColor = primaryColor;
                    if (primaryColor.ToArgb() == 0 && secondaryColor.ToArgb() != 0)
                    {
                        finalColor = secondaryColor;
                    }

                    // Apply the resolved color to the merged workbook
                    mergedWb.SetThemeColor(type, finalColor);
                }

                // Save the merged workbook
                mergedWb.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Merged workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the merge operation:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
