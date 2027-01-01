// Title: Set column width, save the workbook, and read back the persisted width in an Aspose.Cells .NET spreadsheet using C#
// Common Searches: c# Aspose.Cells set column width and verify after saving workbook | how to read persisted column width from a loaded Aspose.Cells workbook | Aspose.Cells column width character units to pixel conversion example | verify column width scaling in Excel after generating file with Aspose.Cells | retrieve column width properties from an XLSX file using Aspose.Cells .NET
// Tags: Aspose.Cells column width setting C# | Aspose.Cells read column width after save | Aspose.Cells character unit pixel conversion | Aspose.Cells workbook persistence verification | Aspose.Cells column scaling em units

using System;
using System.IO;
using Aspose.Cells;

namespace WidthScalableDemo
{
    // The example creates a new workbook, populates a few cells, sets column A's width to 30 character units, saves the file as XLSX, reloads the workbook, and outputs the stored column width along with an approximate pixel measurement to demonstrate that the width setting persists.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the generated workbook
            string outputPath = "WidthScalableDemo.xlsx";

            try
            {
                // -------------------------------------------------
                // 1. Create a new workbook and add some sample data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate a few rows so we can see the column width effect
                sheet.Cells["A1"].PutValue("Header");
                sheet.Cells["A2"].PutValue("Short");
                sheet.Cells["A3"].PutValue("A much longer piece of text that should be clipped if the column is narrow.");

                // -------------------------------------------------
                // 2. Set column width (Aspose.Cells does not expose IsWidthScaled in older versions)
                // -------------------------------------------------
                // The Width property is character‑based. For demonstration we set a large width.
                Column colA = sheet.Cells.Columns[0];
                colA.Width = 30; // Approx. 30 characters wide

                // -------------------------------------------------
                // 3. Save the workbook
                // -------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during workbook creation: {ex.Message}");
                return;
            }

            // -------------------------------------------------
            // 4. Reload the workbook to verify the settings persisted
            // -------------------------------------------------
            if (!File.Exists(outputPath))
            {
                Console.WriteLine($"Error: The file '{outputPath}' was not found.");
                return;
            }

            try
            {
                Workbook loaded = new Workbook(outputPath);
                Worksheet loadedSheet = loaded.Worksheets[0];
                Column loadedColA = loadedSheet.Cells.Columns[0];

                // Output the persisted values
                Console.WriteLine("\n--- Verification after reload ---");
                Console.WriteLine($"Width (character units) : {loadedColA.Width}");

                // Approximate pixel width (Aspose.Cells internal conversion)
                double pixelWidth = loadedColA.Width * 7; // Rough estimate: 1 character ≈ 7 pixels
                Console.WriteLine($"Approx. Pixel Width : {pixelWidth:F2} px");

                // -------------------------------------------------
                // 5. Inform the user to open the file in Excel
                // -------------------------------------------------
                Console.WriteLine("\nOpen the generated file in Microsoft Excel to see the column width.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during workbook reload: {ex.Message}");
            }
        }
    }
}
