using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsSaveExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths (relative to the executable directory)
            string inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.xlsx");

            try
            {
                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    // Load the existing workbook preserving all original formatting
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    // If the input file does not exist, create a new workbook with some formatting
                    Console.WriteLine($"Input file not found. Creating a new workbook with sample formatting at \"{inputPath}\"...");
                    workbook = new Workbook();

                    // Access the first worksheet
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "SampleData";

                    // Populate some data
                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Price");
                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue(1.20);
                    sheet.Cells["A3"].PutValue("Banana");
                    sheet.Cells["B3"].PutValue(0.80);

                    // Apply a simple style to the header row
                    Style headerStyle = workbook.CreateStyle();
                    headerStyle.Font.IsBold = true;
                    headerStyle.ForegroundColor = Color.LightGray;
                    headerStyle.Pattern = BackgroundType.Solid;

                    StyleFlag flag = new StyleFlag();
                    flag.All = true;

                    // Use a Range to apply the style (Cell does not have ApplyStyle)
                    Aspose.Cells.Range headerRange = sheet.Cells.CreateRange("A1:B1");
                    headerRange.ApplyStyle(headerStyle, flag);

                    // Save the newly created workbook so we have an input file for the next run
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook created at \"{inputPath}\".");
                }

                // -------------------------------------------------
                // Modify the workbook (example: add a new row)
                // -------------------------------------------------
                Worksheet ws = workbook.Worksheets[0];

                // Insert a new row after the existing data
                int insertRowIndex = ws.Cells.MaxDataRow + 1;
                ws.Cells.InsertRows(insertRowIndex, 1);
                ws.Cells[insertRowIndex, 0].PutValue("Total");
                ws.Cells[insertRowIndex, 1].Formula = $"=SUM(B2:B{insertRowIndex})";

                // Recalculate formulas to update the total
                workbook.CalculateFormula();

                // -------------------------------------------------
                // Save the modified workbook to XLSX while preserving formatting
                // -------------------------------------------------
                Console.WriteLine($"Saving modified workbook to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved successfully. Original formatting has been preserved.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}