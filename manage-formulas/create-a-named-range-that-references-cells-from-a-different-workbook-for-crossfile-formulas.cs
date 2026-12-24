using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCrossFileNamedRange
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define file names (in the same directory as the executable)
                string sourceFile = "Source.xlsx";
                string targetFile = "Target.xlsx";

                // -------------------------------------------------
                // 1. Create the source workbook with sample data.
                // -------------------------------------------------
                Workbook sourceWb = new Workbook();
                Worksheet sourceWs = sourceWb.Worksheets[0];
                sourceWs.Name = "Sheet1";

                // Populate a 2x2 block with numbers.
                sourceWs.Cells["A1"].PutValue(10);
                sourceWs.Cells["B1"].PutValue(20);
                sourceWs.Cells["A2"].PutValue(30);
                sourceWs.Cells["B2"].PutValue(40);

                // Save the source workbook.
                sourceWb.Save(sourceFile, SaveFormat.Xlsx);
                Console.WriteLine($"Source workbook saved as '{sourceFile}'.");

                // -------------------------------------------------
                // 2. Create the target workbook that will reference the source.
                // -------------------------------------------------
                Workbook targetWb = new Workbook();
                Worksheet targetWs = targetWb.Worksheets[0];
                targetWs.Name = "Sheet1";

                // Add a named range that points to the external workbook.
                // The RefersTo string follows Excel external reference syntax.
                // Note: The file name must be enclosed in single quotes if it contains spaces.
                int nameIndex = targetWb.Worksheets.Names.Add("ExternalData");
                Name externalName = targetWb.Worksheets.Names[nameIndex];
                externalName.RefersTo = $"='[{sourceFile}]Sheet1'!$A$1:$B$2";

                Console.WriteLine("Named range 'ExternalData' created to reference the source workbook.");

                // Use the named range in a formula (e.g., sum all referenced cells).
                targetWs.Cells["C1"].Formula = "=SUM(ExternalData)";

                // Calculate formulas so that the result is stored in the cell.
                targetWb.CalculateFormula();

                // Retrieve and display the calculated value.
                double result = targetWs.Cells["C1"].DoubleValue;
                Console.WriteLine($"Formula result in C1 (SUM of ExternalData): {result}");

                // Save the target workbook.
                targetWb.Save(targetFile, SaveFormat.Xlsx);
                Console.WriteLine($"Target workbook saved as '{targetFile}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}