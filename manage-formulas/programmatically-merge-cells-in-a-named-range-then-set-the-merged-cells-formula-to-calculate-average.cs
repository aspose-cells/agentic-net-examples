using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate sample data that will be averaged
            cells["A1"].PutValue(10);
            cells["A2"].PutValue(20);
            cells["B1"].PutValue(30);
            cells["B2"].PutValue(40);

            // Add a named range at the workbook level (covers A1:B2)
            // The NameCollection.Add(string) overload is used for compatibility
            string sheetName = worksheet.Name; // usually "Sheet1"
            int nameIndex = workbook.Worksheets.Names.Add("MyRange");
            Name namedRangeDef = workbook.Worksheets.Names[nameIndex];
            namedRangeDef.RefersTo = $"'{sheetName}'!$A$1:$B$2";

            // Create a Range object based on the named range
            Aspose.Cells.Range namedRange = cells.CreateRange("MyRange");

            // Merge the cells in the named range
            namedRange.Merge();

            // The top‑left cell of the merged range (A1) now represents the merged cell
            Cell mergedCell = namedRange[0, 0];
            mergedCell.Formula = "=AVERAGE(MyRange)";

            // Recalculate formulas so the average value is materialized
            workbook.CalculateFormula();

            // Output the result to the console for verification
            Console.WriteLine("Merged cell address: " + mergedCell.Name);
            Console.WriteLine("Formula set: " + mergedCell.Formula);
            Console.WriteLine("Calculated value: " + mergedCell.Value);

            // Save the workbook to a file
            string outputPath = "MergedRangeAverage.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine("Workbook saved to: " + outputPath);
        }
        catch (Exception ex)
        {
            // Report any unexpected errors
            Console.WriteLine("Error: " + ex.Message);
        }
    }
}