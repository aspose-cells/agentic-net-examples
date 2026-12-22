using System;
using System.IO;
using Aspose.Cells;

class HyperlinkExample
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Define the cell where the hyperlink will be placed (e.g., A1)
            Cell targetCell = sheet.Cells["A1"];
            targetCell.PutValue("Go to external cell");

            // Build the external reference address.
            // Format: FullPathToWorkbook#SheetName!CellReference
            // Example: C:\Data\OtherWorkbook.xlsx#Data!B5
            string externalWorkbookPath = @"C:\Data\OtherWorkbook.xlsx";
            string externalSheetName = "Data";
            string externalCellReference = "B5";

            // Ensure the external workbook path is valid to avoid FileNotFoundException
            if (!File.Exists(externalWorkbookPath))
            {
                Console.WriteLine($"Warning: External workbook not found at '{externalWorkbookPath}'. The hyperlink will still be created.");
            }

            string hyperlinkAddress = $"{externalWorkbookPath}#{externalSheetName}!{externalCellReference}";

            // Add the hyperlink (returns the index) and then retrieve the Hyperlink object
            int hyperlinkIndex = sheet.Hyperlinks.Add(
                targetCell.Row,
                targetCell.Column,
                1,
                1,
                hyperlinkAddress);

            Hyperlink hyperlink = sheet.Hyperlinks[hyperlinkIndex];
            hyperlink.TextToDisplay = "Go to external cell";
            hyperlink.ScreenTip = "Opens OtherWorkbook.xlsx and selects Data!B5";

            // Save the workbook to a file
            string outputPath = "HyperlinkToExternalCell.xlsx";
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath)) ?? Directory.GetCurrentDirectory();

            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}