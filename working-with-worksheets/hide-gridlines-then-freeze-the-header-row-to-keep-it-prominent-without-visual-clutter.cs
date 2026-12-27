using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsGridlinesAndFreeze
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a new one with sample data
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();

                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleData";

                    // Add header row
                    ws.Cells["A1"].PutValue("ID");
                    ws.Cells["B1"].PutValue("Name");
                    ws.Cells["C1"].PutValue("Quantity");
                    ws.Cells["D1"].PutValue("Price");

                    // Add some sample rows
                    ws.Cells["A2"].PutValue(1);
                    ws.Cells["B2"].PutValue("Apple");
                    ws.Cells["C2"].PutValue(10);
                    ws.Cells["D2"].PutValue(0.5);

                    ws.Cells["A3"].PutValue(2);
                    ws.Cells["B3"].PutValue("Banana");
                    ws.Cells["C3"].PutValue(20);
                    ws.Cells["D3"].PutValue(0.3);

                    ws.Cells["A4"].PutValue(3);
                    ws.Cells["B4"].PutValue("Orange");
                    ws.Cells["C4"].PutValue(15);
                    ws.Cells["D4"].PutValue(0.4);
                }

                // Access the first worksheet (or the one we just created)
                Worksheet worksheet = workbook.Worksheets[0];

                // Hide gridlines
                worksheet.IsGridlinesVisible = false;
                Console.WriteLine("Gridlines have been hidden.");

                // Freeze the header row (first row). Freeze at cell A2 so that row 1 stays visible.
                // Using the overload that accepts cell name, number of frozen rows, and number of frozen columns.
                worksheet.FreezePanes("A2", 1, 0);
                Console.WriteLine("Header row has been frozen.");

                // Optional: Auto-fit columns for better appearance
                worksheet.AutoFitColumns();

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Ensure resources are released
                if (workbook != null)
                {
                    workbook.Dispose();
                }
            }
        }
    }
}