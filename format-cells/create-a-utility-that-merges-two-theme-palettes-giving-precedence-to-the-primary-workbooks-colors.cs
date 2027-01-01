// Title: Combine theme palettes of two Excel workbooks, giving priority to the primary workbook’s colors with Aspose.Cells for .NET
// Common Searches: how to copy theme colors from one workbook to another using Aspose.Cells C# | C# merge Excel theme palettes with primary workbook precedence | Aspose.Cells set theme color from primary workbook when merging files | programmatically combine Excel theme palettes in .NET | merge two .xlsx files theme colors using Aspose.Cells API
// Tags: merge workbook theme colors Aspose.Cells | primary workbook color priority | SetThemeColor API C# | ThemeColorType usage .NET | copy workbook content Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace ThemePaletteMerger
{
    // The utility loads a primary and a secondary workbook, copies the primary workbook into a new workbook, iterates through all ThemeColorType values, and sets each theme color in the merged workbook to the primary workbook's color when defined, otherwise to the secondary's color, then saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: ThemePaletteMerger.exe <primary.xlsx> <secondary.xlsx> <output.xlsx>");
                return;
            }

            string primaryPath = args[0];
            string secondaryPath = args[1];
            string outputPath = args[2];

            // Verify input files exist
            if (!File.Exists(primaryPath))
            {
                Console.WriteLine($"Primary workbook not found: {primaryPath}");
                return;
            }

            if (!File.Exists(secondaryPath))
            {
                Console.WriteLine($"Secondary workbook not found: {secondaryPath}");
                return;
            }

            try
            {
                // Load the two workbooks
                Workbook primaryWb = new Workbook(primaryPath);
                Workbook secondaryWb = new Workbook(secondaryPath);

                // Create a new workbook and copy the primary workbook's content into it
                Workbook mergedWb = new Workbook();
                mergedWb.Copy(primaryWb);

                // Merge theme colors – primary colors take precedence
                foreach (ThemeColorType type in Enum.GetValues(typeof(ThemeColorType)))
                {
                    Color primaryColor = primaryWb.GetThemeColor(type);
                    Color secondaryColor = secondaryWb.GetThemeColor(type);

                    // Use primary color if it is defined; otherwise fallback to secondary
                    Color chosenColor = !primaryColor.IsEmpty ? primaryColor : secondaryColor;

                    mergedWb.SetThemeColor(type, chosenColor);
                }

                // Save the merged workbook
                mergedWb.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Merged workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the merge process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
