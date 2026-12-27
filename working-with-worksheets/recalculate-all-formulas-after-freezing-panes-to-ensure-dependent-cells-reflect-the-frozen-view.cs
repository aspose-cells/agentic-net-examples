using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = "output_frozen.xlsx";

            Workbook workbook;

            // Load existing workbook if provided, otherwise create a new one with sample data
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook (input file not found).");

                // Populate sample data with formulas
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleData";

                ws.Cells["A1"].PutValue("Quantity");
                ws.Cells["B1"].PutValue("UnitPrice");
                ws.Cells["C1"].PutValue("LineTotal");

                for (int i = 2; i <= 5; i++)
                {
                    ws.Cells[$"A{i}"].PutValue(i - 1);                 // Quantity
                    ws.Cells[$"B{i}"].PutValue(10 * (i - 1));         // UnitPrice
                    ws.Cells[$"C{i}"].Formula = $"=A{i}*B{i}";       // LineTotal formula
                }

                // Grand total formula
                ws.Cells["C7"].Formula = "=SUM(C2:C5)";

                Console.WriteLine("Added sample data with formulas.");
            }

            // Access the first worksheet (or the one we just created)
            Worksheet worksheet = workbook.Worksheets[0];

            // Freeze panes at cell D4 with 3 frozen rows and 3 frozen columns
            // Using the string overload: FreezePanes(string cellName, int freezedRows, int freezedColumns)
            worksheet.FreezePanes("D4", 3, 3);
            Console.WriteLine("Frozen panes at cell D4 (3 rows, 3 columns).");

            // Recalculate all formulas after freezing panes
            workbook.CalculateFormula();
            Console.WriteLine("Recalculated all formulas.");

            // Save the workbook to the output file
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}