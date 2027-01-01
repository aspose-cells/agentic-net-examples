// Title: How to set an external workbook reference formula in a cell with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set formula that points to another workbook | Create external link formula in Excel using Aspose.Cells SetFormula | Reference a cell from a different .xlsx file with Aspose.Cells .NET | Calculate external workbook formulas after assigning them in Aspose.Cells | Example of linking two Excel files via formula in Aspose.Cells
// Tags: Aspose.Cells SetFormula external workbook | external reference formula C# Aspose.Cells | link two Excel files Aspose.Cells .NET | calculate external workbook formulas Aspose.Cells | assign external cell reference Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExternalFormulaDemo
{
    // The sample creates a source workbook (Source.xlsx) with data, saves it, then creates a target workbook (Target.xlsx). Using the SetFormula method, it assigns the formula ='[Source.xlsx]DataSheet'!A1 to cell A1 of the target workbook, calculates the formulas, saves the file, and displays the evaluated value, demonstrating how to reference and compute values from an external Excel file with Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for the workbooks
                string sourcePath = Path.Combine(Directory.GetCurrentDirectory(), "Source.xlsx");
                string targetPath = Path.Combine(Directory.GetCurrentDirectory(), "Target.xlsx");

                // -----------------------------------------------------------------
                // 1. Create the source workbook that will be referenced externally
                // -----------------------------------------------------------------
                Workbook sourceWb = new Workbook();
                Worksheet sourceWs = sourceWb.Worksheets[0];
                sourceWs.Name = "DataSheet";

                // Put some sample data in the source workbook
                sourceWs.Cells["A1"].PutValue(123);
                sourceWs.Cells["B1"].PutValue("External");
                sourceWs.Cells["C1"].PutValue(DateTime.Now);

                // Save the source workbook to disk
                sourceWb.Save(sourcePath, SaveFormat.Xlsx);
                Console.WriteLine($"Source workbook created at: {sourcePath}");

                // -----------------------------------------------------------------
                // 2. Create the target workbook where we will set an external formula
                // -----------------------------------------------------------------
                Workbook targetWb = new Workbook();
                Worksheet targetWs = targetWb.Worksheets[0];
                targetWs.Name = "ResultSheet";

                // -----------------------------------------------------------------
                // 3. Set an external reference formula in cell A1 of the target workbook
                // -----------------------------------------------------------------
                // Formula format: ='[FileName]SheetName'!CellReference
                string externalFormula = $"='[{Path.GetFileName(sourcePath)}]DataSheet'!A1";

                // Assign the formula to the cell
                targetWs.Cells["A1"].Formula = externalFormula;
                Console.WriteLine($"Formula set in Target workbook cell A1: {externalFormula}");

                // -----------------------------------------------------------------
                // 4. Calculate formulas in the target workbook
                // -----------------------------------------------------------------
                targetWb.CalculateFormula();

                // -----------------------------------------------------------------
                // 5. Save the target workbook
                // -----------------------------------------------------------------
                targetWb.Save(targetPath, SaveFormat.Xlsx);
                Console.WriteLine($"Target workbook saved at: {targetPath}");

                // -----------------------------------------------------------------
                // 6. Display the evaluated result from the target workbook
                // -----------------------------------------------------------------
                object result = targetWs.Cells["A1"].Value;
                Console.WriteLine($"Evaluated value in Target!A1 (should match Source!A1): {result}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }

            // Keep console window open when run from IDE
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }
    }
}
