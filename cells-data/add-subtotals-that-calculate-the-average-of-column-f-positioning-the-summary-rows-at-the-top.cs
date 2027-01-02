using System;
using System.IO;
using Aspose.Cells;

namespace AddAverageSubtotal
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input Excel file. Change as needed.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook;

            // Load existing workbook or create a new one with sample data.
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a new workbook with sample data for demonstration.
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                Cells cells = ws.Cells;

                // Header row
                cells[0, 0].PutValue("ID");
                cells[0, 1].PutValue("Name");
                cells[0, 2].PutValue("Category");
                cells[0, 3].PutValue("Quantity");
                cells[0, 4].PutValue("Price");
                cells[0, 5].PutValue("Score"); // Column F (index 5)

                // Sample data rows
                for (int i = 1; i <= 10; i++)
                {
                    cells[i, 0].PutValue(i);                     // ID
                    cells[i, 1].PutValue($"Item {i}");           // Name
                    cells[i, 2].PutValue(i % 2 == 0 ? "A" : "B"); // Category
                    cells[i, 3].PutValue(10 + i);                // Quantity
                    cells[i, 4].PutValue(5.5 + i);               // Price
                    cells[i, 5].PutValue(50 + i * 2);            // Score (Column F)
                }

                Console.WriteLine("Created a new workbook with sample data.");
            }

            // Work with the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cellsRef = worksheet.Cells;

            // Determine the last used row in the worksheet.
            int lastRow = cellsRef.MaxDataRow; // zero‑based index of the last row containing data
            if (lastRow < 0)
            {
                Console.WriteLine("Worksheet contains no data.");
                return;
            }

            // Insert a new row at the top (row index 0) to hold the subtotal.
            // This shifts all existing rows down by one.
            worksheet.Cells.InsertRows(0, 1);
            Console.WriteLine("Inserted a new row at the top for the average subtotal.");

            // After insertion, data now starts at row 1.
            int dataStartRow = 1; // zero‑based
            int dataEndRow = lastRow + 1; // because we shifted rows down by one

            // Column F is index 5 (zero‑based). Build the range string for the AVERAGE formula.
            // Example: =AVERAGE(F2:F11)
            string startCell = CellsHelper.CellIndexToName(dataStartRow, 5); // e.g., "F2"
            string endCell = CellsHelper.CellIndexToName(dataEndRow, 5);   // e.g., "F11"
            string averageFormula = $"=AVERAGE({startCell}:{endCell})";

            // Place the formula in the newly inserted top row, column F (index 5).
            cellsRef[0, 5].Formula = averageFormula;

            // Optionally, add a label in column E to describe the subtotal.
            cellsRef[0, 4].PutValue("Average of Score");

            // Apply a simple style to make the subtotal row stand out.
            Style style = workbook.CreateStyle();
            style.Font.IsBold = true;
            style.ForegroundColor = System.Drawing.Color.LightYellow;
            style.Pattern = BackgroundType.Solid;
            StyleFlag flag = new StyleFlag
            {
                FontBold = true,
                CellShading = true
            };
            cellsRef[0, 4].SetStyle(style, flag);
            cellsRef[0, 5].SetStyle(style, flag);

            // Save the workbook.
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with average subtotal at the top: \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}