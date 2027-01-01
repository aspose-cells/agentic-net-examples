using System;
using System.IO;
using Aspose.Cells;

namespace NamedRangeFormulaPropagation
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate cells A1:A3 with initial numeric values
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);

                // 3. Define a named range "MyRange" that refers to A1:A3.
                // The Names collection is accessed via the Worksheets collection.
                string sheetName = sheet.Name; // usually "Sheet1"
                NameCollection names = workbook.Worksheets.Names;
                int nameIndex = names.Add("MyRange"); // add the name
                Name myRange = names[nameIndex];
                myRange.RefersTo = $"={sheetName}!$A$1:$A$3";

                // 4. In cell B1, set a formula that sums the named range
                cells["B1"].Formula = "=SUM(MyRange)";

                // 5. Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // 6. Output the initial result of the formula
                Console.WriteLine("Initial SUM(MyRange) = " + cells["B1"].StringValue);

                // 7. Update the data within the named range (change A2 from 20 to 50)
                cells["A2"].PutValue(50);

                // 8. Recalculate formulas to propagate the change
                workbook.CalculateFormula();

                // 9. Output the updated result of the formula
                Console.WriteLine("Updated SUM(MyRange) = " + cells["B1"].StringValue);

                // 10. Save the workbook to verify the result in Excel
                string outputPath = "NamedRangeFormulaPropagation.xlsx";

                // Ensure the directory exists before saving
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}