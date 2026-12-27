using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Input and output file paths
        const string inputFile = "input.xlsx";
        const string outputFile = "output.xlsx";

        // Ensure the input file exists; if not, create a sample workbook with data
        if (!File.Exists(inputFile))
        {
            try
            {
                var sampleWb = new Workbook();
                var sheet = sampleWb.Worksheets[0];
                sheet.Name = "Source";

                // Populate sample data
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Bob");

                // Save the sample workbook
                sampleWb.Save(inputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Sample input file \"{inputFile}\" created.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample input file: {ex.Message}");
                return;
            }
        }

        // Load the workbook
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputFile);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook \"{inputFile}\": {ex.Message}");
            return;
        }

        // Assume the source data is on the first worksheet
        Worksheet srcSheet = workbook.Worksheets[0];

        // Determine the used range (including headers)
        int firstRow = srcSheet.Cells.MaxDataRow >= 0 ? srcSheet.Cells.MinDataRow : 0;
        int firstCol = srcSheet.Cells.MaxDataColumn >= 0 ? srcSheet.Cells.MinDataColumn : 0;
        int rowCount = srcSheet.Cells.MaxDataRow - srcSheet.Cells.MinDataRow + 1;
        int colCount = srcSheet.Cells.MaxDataColumn - srcSheet.Cells.MinDataColumn + 1;

        // Add a new worksheet that will receive the copy
        Worksheet destSheet = workbook.Worksheets.Add("TableCopy");

        // Destination start cell (A1)
        const int destRow = 0;
        const int destCol = 0;

        // Copy the range with all content (values, formulas, formatting)
        try
        {
            // Create source and destination ranges
            Aspose.Cells.Range srcRange = srcSheet.Cells.CreateRange(firstRow, firstCol, rowCount, colCount);
            Aspose.Cells.Range destRange = destSheet.Cells.CreateRange(destRow, destCol, rowCount, colCount);

            // Use PasteOptions to preserve everything
            var pasteOptions = new PasteOptions
            {
                PasteType = PasteType.All,
                SkipBlanks = false,
                Transpose = false
            };

            // Perform the copy
            destRange.Copy(srcRange, pasteOptions);
            Console.WriteLine("Range copied successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during range copy: {ex.Message}");
            return;
        }

        // Recalculate formulas to ensure correct results
        try
        {
            workbook.CalculateFormula();
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during formula calculation: {ex.Message}");
        }

        // Save the modified workbook
        try
        {
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}