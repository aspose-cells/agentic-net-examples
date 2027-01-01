// Title: Apply a global Arial sans‑serif font to every worksheet in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to set a default Arial font for all worksheets with Aspose.Cells C# | apply a global sans‑serif font theme to an existing Excel file using Aspose.Cells .NET | Aspose.Cells C# apply style to entire worksheet range | change workbook theme font to Arial programmatically with Aspose.Cells | C# code to update font scheme of an Excel workbook using Aspose.Cells | apply StyleFlag All to all sheets Aspose.Cells example
// Tags: global workbook font style Aspose.Cells | default worksheet font Arial C# | apply global font via StyleFlag Aspose.Cells | programmatic Excel theme font update Aspose.Cells | save workbook with custom sans‑serif font XLSX Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace UpdateThemeFontScheme
{
    // The example loads an existing workbook (or creates a new one), creates a Style with the Arial font, iterates through each worksheet and applies the style to the entire sheet using a StyleFlag with All set to true, then saves the workbook as an XLSX file, resulting in a workbook that uses the Arial sans‑serif font globally.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Load an existing workbook if it exists; otherwise create a new one.
                // -----------------------------------------------------------------
                string inputPath = "input.xlsx";
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    workbook = new Workbook();
                }

                // -----------------------------------------------------------------
                // 2. Apply a sans‑serif font (Arial) globally.
                //    Aspose.Cells does not expose a direct SetThemeFont method,
                //    so we set the default style font and apply it to all worksheets.
                // -----------------------------------------------------------------
                Style globalStyle = workbook.CreateStyle();
                globalStyle.Font.Name = "Arial";

                // Apply the style to every worksheet's used range.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Apply to the entire sheet.
                    sheet.Cells.ApplyStyle(globalStyle, new StyleFlag { All = true });
                }

                // -----------------------------------------------------------------
                // 3. Save the workbook.
                // -----------------------------------------------------------------
                string outputPath = "Workbook_With_SansSerifTheme.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The workbook now uses the sans‑serif font 'Arial' globally.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while updating the workbook's font scheme:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
