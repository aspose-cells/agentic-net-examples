// Title: Set built‑in and custom document properties, change default style, rename a worksheet, add data and formulas, then save the workbook as XLSX with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set author built‑in document property | How to add a custom document property to an Excel file using Aspose.Cells .NET | Change default workbook font style with Aspose.Cells API | Rename first worksheet and add a SUM formula in Aspose.Cells C# | Save modified Excel workbook to XLSX preserving changes using Aspose.Cells
// Tags: set built‑in document property Aspose.Cells | add custom document property .NET | modify default workbook style Aspose.Cells | rename worksheet Aspose.Cells | insert formula and recalculate Aspose.Cells | save workbook as XLSX Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an existing Excel file or creates a new workbook, sets the built‑in Author property, adds or updates a custom "Processed" property, changes the default font to Calibri 11, ensures a worksheet exists, renames the first sheet, writes sample data and a SUM formula, recalculates formulas, and finally saves the workbook to a new XLSX file while preserving all modifications.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths (adjust as needed)
        string inputPath = "input.xlsx";
        string outputPath = "output_modified.xlsx";

        Workbook workbook = null;

        try
        {
            // Load an existing workbook if it exists; otherwise create a new one
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine($"Input file \"{inputPath}\" not found. Created a new workbook.");
            }

            // -------------------------------------------------
            // Modify several workbook properties
            // -------------------------------------------------

            // 1. Built‑in document property: Author
            // The built‑in collection always contains the "Author" property, so we can set it directly.
            workbook.BuiltInDocumentProperties["Author"].Value = "Aspose Sample";

            // 2. Custom document property: Processed = true
            if (!workbook.CustomDocumentProperties.Contains("Processed"))
                workbook.CustomDocumentProperties.Add("Processed", true);
            else
                workbook.CustomDocumentProperties["Processed"].Value = true;

            // 3. Default style changes (font name and size)
            workbook.DefaultStyle.Font.Name = "Calibri";
            workbook.DefaultStyle.Font.Size = 11;

            // Ensure there is at least one worksheet before accessing it
            if (workbook.Worksheets.Count == 0)
                workbook.Worksheets.Add();

            // 4. Rename the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "ModifiedSheet";

            // 5. Write sample data into cells
            sheet.Cells["A1"].PutValue("Sample Data");
            sheet.Cells["B1"].PutValue(DateTime.Now);
            sheet.Cells["C1"].PutValue(12345);

            // 6. Add a simple formula and recalculate
            sheet.Cells["A2"].PutValue("Total");
            sheet.Cells["B2"].Formula = "SUM(C1:C10)";
            workbook.CalculateFormula();

            // -------------------------------------------------
            // Save the workbook to XLSX format preserving changes
            // -------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
        finally
        {
            workbook?.Dispose();
        }
    }
}
