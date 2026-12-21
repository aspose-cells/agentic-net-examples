// Title: Adding variance (Var) subtotals to column I with outline grouping in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# code to apply Var subtotal on a column with Aspose.Cells | Aspose.Cells Subtotal method example grouping by column A and summarizing column I | Enable outline view and add variance subtotals in an Excel file using Aspose.Cells for .NET | How to calculate variance subtotals with Aspose.Cells SubtotalSetting in C# | Create Excel workbook with grouped variance subtotals using Aspose.Cells API
// Tags: Aspose.Cells Subtotal function Var | outline view grouping Aspose.Cells | variance calculation subtotal Excel | group by column A subtotal Aspose.Cells | C# Excel workbook subtotal example

using System;
using System.IO;
using Aspose.Cells;

namespace AddSubtotalExample
{
    // The sample program loads or creates an Excel workbook, populates columns A (category) and I (numeric values), enables outline display, defines the used cell range, and uses the Worksheet.Cells.Subtotal method with the Var function to calculate variance for column I grouped by column A. It inserts page breaks, places summary rows below each group, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the input workbook (if you have an existing file)
                string inputPath = "input.xlsx";
                // Path to the output workbook
                string outputPath = "output.xlsx";

                Workbook workbook;

                if (File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a new workbook with sample data
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Data";

                    // Populate sample data (A1:I10)
                    // Column A will be used as the grouping column (e.g., Category)
                    // Column I will contain numeric values for which we calculate VAR
                    ws.Cells["A1"].PutValue("Category");
                    ws.Cells["I1"].PutValue("Amount");

                    string[] categories = { "Alpha", "Beta", "Alpha", "Beta", "Alpha", "Beta", "Alpha", "Beta", "Alpha", "Beta" };
                    Random rnd = new Random();

                    for (int row = 2; row <= 11; row++)
                    {
                        ws.Cells[$"A{row}"].PutValue(categories[row - 2]);
                        ws.Cells[$"I{row}"].PutValue(rnd.NextDouble() * 100); // random amount
                    }

                    Console.WriteLine("Created sample workbook with data in columns A and I.");
                }

                // Get the first worksheet (or you can select by name)
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure outline (grouping) is visible
                worksheet.IsOutlineShown = true;

                // Determine the used range to apply subtotals
                // We'll use the first row as header and the last used row/column
                int firstRow = worksheet.Cells.MinRow;
                int lastRow = worksheet.Cells.MaxRow;
                int firstCol = worksheet.Cells.MinColumn;
                int lastCol = worksheet.Cells.MaxColumn;

                // Build the cell area string (e.g., "A1:I10")
                string startCell = CellsHelper.CellIndexToName(firstRow, firstCol);
                string endCell = CellsHelper.CellIndexToName(lastRow, lastCol);
                CellArea area = CellArea.CreateCellArea(startCell, endCell);

                // Parameters for Subtotal:
                // groupBy: column index to group by (we use column A => index 0)
                // function: Var (variance)
                // totalList: array of column indexes to which the subtotal is added (column I => index 8)
                // replace: true (replace existing subtotals if any)
                // pageBreaks: true (insert page breaks between groups)
                // summaryBelowData: true (place summary rows below each group)
                int groupByColumnIndex = 0; // Column A
                ConsolidationFunction subtotalFunction = ConsolidationFunction.Var;
                int[] totalList = new int[] { 8 }; // Column I (zero‑based index)

                worksheet.Cells.Subtotal(
                    area,
                    groupByColumnIndex,
                    subtotalFunction,
                    totalList,
                    replace: true,
                    pageBreaks: true,
                    summaryBelowData: true);

                // Retrieve the generated SubtotalSetting to confirm properties (optional)
                SubtotalSetting setting = worksheet.Cells.RetrieveSubtotalSetting(area);
                Console.WriteLine($"Subtotal applied. SummaryBelowData = {setting.SummaryBelowData}, GroupBy column index = {setting.GroupBy}");

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with subtotals to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while adding subtotals:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
