using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        // Paths for the source workbooks and the output HTML file.
        // Adjust these paths as needed for your environment.
        string workbookPath1 = "Workbook1.xlsx";
        string workbookPath2 = "Workbook2.xlsx";
        string outputHtmlPath = "MergedWorkbook.html";

        try
        {
            // Ensure the Aspose.Cells license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            // Load or create the first workbook.
            Workbook mergedWorkbook = LoadOrCreateWorkbook(workbookPath1, "First");

            // Load the second workbook.
            Workbook secondWorkbook = LoadOrCreateWorkbook(workbookPath2, "Second");

            // Merge: copy all worksheets from the second workbook into the merged workbook.
            foreach (Worksheet sheet in secondWorkbook.Worksheets)
            {
                // AddCopy expects the source sheet name, not the Worksheet object.
                mergedWorkbook.Worksheets.AddCopy(sheet.Name);
            }

            // Optional: remove the default empty sheet if it still exists and there are other sheets.
            if (mergedWorkbook.Worksheets.Count > 1 && mergedWorkbook.Worksheets[0].Name == "Sheet1")
            {
                mergedWorkbook.Worksheets.RemoveAt(0);
            }

            // Configure HTML save options.
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                ExportGridLines = true,
                ExportImagesAsBase64 = true,
                ExportActiveWorksheetOnly = false, // Export the whole workbook.
                ExportHiddenWorksheet = true       // Include hidden sheets.
                // Additional options can be set here if needed.
            };

            // Save the merged workbook as an HTML file.
            mergedWorkbook.Save(outputHtmlPath, htmlOptions);

            Console.WriteLine($"Merged workbook has been saved as HTML to: {Path.GetFullPath(outputHtmlPath)}");
            Console.WriteLine("Open the file in a web browser to inspect the content.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while generating the HTML representation:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }

    /// <summary>
    /// Loads a workbook from the specified path. If the file does not exist,
    /// a new workbook with sample data is created, saved to that path, and returned.
    /// </summary>
    /// <param name="path">The file path of the workbook.</param>
    /// <param name="prefix">A prefix used for naming sample worksheets.</param>
    /// <returns>An instance of <see cref="Workbook"/>.</returns>
    private static Workbook LoadOrCreateWorkbook(string path, string prefix)
    {
        try
        {
            if (File.Exists(path))
            {
                Console.WriteLine($"Loading existing workbook: {path}");
                return new Workbook(path);
            }

            Console.WriteLine($"File not found: {path}. Creating a sample workbook.");
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = $"{prefix}Sheet";

            // Populate sample data.
            ws.Cells["A1"].PutValue("Item");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["A2"].PutValue($"{prefix} Apple");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["A3"].PutValue($"{prefix} Banana");
            ws.Cells["B3"].PutValue(20);

            // Save the sample workbook for future runs.
            wb.Save(path);
            Console.WriteLine($"Sample workbook saved to: {Path.GetFullPath(path)}");
            return wb;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Failed to load or create workbook '{path}': {ex.Message}");
            throw; // Re‑throw to be handled by the caller.
        }
    }
}