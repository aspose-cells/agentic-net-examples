using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Initialize a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet (source)
            Worksheet sourceSheet = workbook.Worksheets[0];
            sourceSheet.Name = "SourceSheet";

            // Populate some data in the source sheet
            sourceSheet.Cells["A1"].PutValue("Item");
            sourceSheet.Cells["B1"].PutValue("Quantity");
            sourceSheet.Cells["A2"].PutValue("Apple");
            sourceSheet.Cells["B2"].PutValue(10);
            sourceSheet.Cells["A3"].PutValue("Banana");
            sourceSheet.Cells["B3"].PutValue(20);

            // Create a named range on the source sheet with absolute references
            Aspose.Cells.Range sourceRange = sourceSheet.Cells.CreateRange("$A$2:$B$3");
            sourceRange.Name = "SourceRange";

            Console.WriteLine($"Created named range '{sourceRange.Name}' with address {sourceRange.RefersTo}");

            // Add a second worksheet (target)
            int targetIndex = workbook.Worksheets.Add();
            Worksheet targetSheet = workbook.Worksheets[targetIndex];
            targetSheet.Name = "TargetSheet";

            // Define where the range will be copied to on the target sheet
            Aspose.Cells.Range targetRange = targetSheet.Cells.CreateRange("$C$2:$D$3");

            // Copy the source range (data, formulas, formatting, etc.) to the target range
            sourceRange.Copy(targetRange);

            // Create a named range on the target sheet that points to the copied cells
            targetRange.Name = "CopiedRange";

            Console.WriteLine($"Created named range '{targetRange.Name}' with address {targetRange.RefersTo}");

            // Verify that the absolute references are preserved
            Console.WriteLine($"SourceRange RefersTo: {sourceRange.RefersTo}");
            Console.WriteLine($"CopiedRange RefersTo: {targetRange.RefersTo}");

            // Save the workbook to a file
            string outputPath = "NamedRangeCopyDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}