using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Path where the resulting workbook will be saved
        const string outputPath = "HiddenNamedRange.xlsx";

        try
        {
            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // ------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 2. Populate some data (optional – just to have cells to refer to)
            // ------------------------------------------------------------
            sheet.Cells["A1"].PutValue("Item");
            sheet.Cells["B1"].PutValue("Price");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(2.5);
            sheet.Cells["A3"].PutValue("Orange");
            sheet.Cells["B3"].PutValue(1.8);

            // ------------------------------------------------------------
            // 3. Add a named range that refers to A2:B3
            // ------------------------------------------------------------
            string sheetName = sheet.Name; // e.g., "Sheet1"
            // Add the name first; then set its reference
            int nameIndex = workbook.Worksheets.Names.Add("MyHiddenRange");
            Name myRange = workbook.Worksheets.Names[nameIndex];
            myRange.RefersTo = $"='{sheetName}'!$A$2:$B$3";

            // ------------------------------------------------------------
            // 4. Hide the named range from the Name Manager
            // ------------------------------------------------------------
            myRange.IsVisible = false;

            // ------------------------------------------------------------
            // 5. Save the workbook
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            Console.WriteLine("The named range \"MyHiddenRange\" is hidden and will not appear in Excel's Name Manager.");
        }
        catch (Exception ex)
        {
            // Report any runtime errors (e.g., licensing, I/O)
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}