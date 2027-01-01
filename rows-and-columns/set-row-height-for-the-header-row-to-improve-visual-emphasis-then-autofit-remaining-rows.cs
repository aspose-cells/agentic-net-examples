// Title: Set header row height and auto‑fit other rows in an Excel file using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set height of first row and auto‑fit remaining rows | How to apply custom row height to header and auto‑adjust other rows in .xlsx with Aspose.Cells | C# Aspose.Cells AutoFitRow for data rows while keeping header height fixed | Adjust row heights programmatically in Excel using Aspose.Cells .NET API | Set explicit row height then auto‑fit rows based on content Aspose.Cells example
// Tags: explicit header row height Aspose.Cells | Worksheet.AutoFitRow method C# | Excel row height adjustment .NET | custom row height for header Aspose | dynamic row height based on cell content Aspose

using System;
using System.IO;
using Aspose.Cells;

namespace RowHeightAndAutoFitDemo
{
    // The sample loads or creates an Excel workbook, sets the first row's height to 30 points, auto‑fits all subsequent rows according to their cell contents, saves the file as output.xlsx, and properly disposes the workbook resources.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load an existing workbook if it exists; otherwise create a new one
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("Input file not found. Creating a new workbook with sample data...");
                    workbook = new Workbook();

                    // Populate sample data (including a header row)
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleData";

                    // Header row
                    ws.Cells["A1"].PutValue("Product");
                    ws.Cells["B1"].PutValue("Category");
                    ws.Cells["C1"].PutValue("Price");
                    ws.Cells["D1"].PutValue("Quantity");

                    // Sample data rows
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue("Fruit");
                    ws.Cells["C2"].PutValue(0.5);
                    ws.Cells["D2"].PutValue(120);

                    ws.Cells["A3"].PutValue("Banana");
                    ws.Cells["B3"].PutValue("Fruit");
                    ws.Cells["C3"].PutValue(0.3);
                    ws.Cells["D3"].PutValue(200);

                    ws.Cells["A4"].PutValue("Carrot");
                    ws.Cells["B4"].PutValue("Vegetable");
                    ws.Cells["C4"].PutValue(0.2);
                    ws.Cells["D4"].PutValue(150);
                }

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Set explicit height for the header row (row index 0)
                // ------------------------------------------------------------
                const double headerRowHeight = 30.0; // Height in points
                worksheet.Cells.Rows[0].Height = headerRowHeight;
                Console.WriteLine($"Header row height set to {headerRowHeight} points.");

                // ------------------------------------------------------------
                // 2. Auto‑fit the remaining rows (rows 1 .. MaxDataRow)
                // ------------------------------------------------------------
                int maxDataRow = worksheet.Cells.MaxDataRow; // zero‑based index of the last row containing data
                int maxDataColumn = worksheet.Cells.MaxDataColumn; // zero‑based index of the last column containing data

                if (maxDataRow > 0)
                {
                    // AutoFitRow(startRow, endRow, startColumn, endColumn)
                    // This will adjust each row's height based on the content within the specified column range.
                    worksheet.AutoFitRow(1, maxDataRow, 0, maxDataColumn);
                    Console.WriteLine($"Auto‑fitted rows 2 through {maxDataRow + 1} based on columns A through {CellIndexToName(maxDataColumn)}.");
                }
                else
                {
                    Console.WriteLine("No data rows found to auto‑fit.");
                }

                // ------------------------------------------------------------
                // 3. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Ensure resources are released
                workbook?.Dispose();
            }
        }

        private static string CellIndexToName(int columnIndex)
        {
            const string letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
            string result = string.Empty;
            int dividend = columnIndex + 1;

            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                result = letters[modulo] + result;
                dividend = (dividend - modulo) / 26;
            }

            return result;
        }
    }
}
