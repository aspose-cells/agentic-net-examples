// Title: Export a PivotTable's data rows to CSV using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export pivot table rows to CSV file | How to write PivotTable DataBodyRange to a comma‑separated file with Aspose.Cells | C# extract pivot table column headers and data into CSV using Aspose | Refresh pivot cache and generate UTF‑8 CSV from a pivot table in .NET | Save pivot table data as CSV with Aspose.Cells StreamWriter example
// Tags: Aspose.Cells pivot table CSV export | C# write DataBodyRange to comma separated values | pivot column header extraction Aspose.Cells | refresh pivot cache before CSV generation | escape CSV fields in Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableCsvExport
{
    // The sample loads an Excel workbook (creating one with a pivot table if missing), refreshes the pivot cache, calculates the pivot, then extracts column headers and the DataBodyRange. Each cell value is escaped for CSV compliance and written line‑by‑line to a UTF‑8 encoded CSV file using StreamWriter.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "PivotTableDemo.xlsx";
            const string outputCsv = "PivotExport.csv";

            try
            {
                // Ensure the input workbook exists; if not, create a sample workbook with a pivot table
                if (!File.Exists(inputFile))
                {
                    CreateSampleWorkbookWithPivot(inputFile);
                    Console.WriteLine($"Sample workbook created: {inputFile}");
                }

                // Load the workbook
                using (Workbook workbook = new Workbook(inputFile))
                {
                    Worksheet sheet = workbook.Worksheets[0];

                    if (sheet.PivotTables.Count == 0)
                    {
                        Console.WriteLine("No pivot tables found in the worksheet.");
                        return;
                    }

                    PivotTable pivot = sheet.PivotTables[0];

                    // Refresh data using the recommended API
                    pivot.PivotCache?.Refresh();
                    pivot.CalculateData();

                    CellArea dataArea = pivot.DataBodyRange;

                    // Verify that the data area contains cells
                    if (dataArea.StartRow > dataArea.EndRow || dataArea.StartColumn > dataArea.EndColumn)
                    {
                        Console.WriteLine("Pivot table contains no data to export.");
                        return;
                    }

                    using (StreamWriter writer = new StreamWriter(outputCsv, false, Encoding.UTF8))
                    {
                        // Export column headers if they exist
                        CellArea colHeaderArea = pivot.ColumnRange;
                        if (colHeaderArea.StartRow <= colHeaderArea.EndRow && colHeaderArea.StartColumn <= colHeaderArea.EndColumn)
                        {
                            for (int r = colHeaderArea.StartRow; r <= colHeaderArea.EndRow; r++)
                            {
                                WriteCsvLine(sheet.Cells, r, colHeaderArea.StartColumn, colHeaderArea.EndColumn, writer);
                            }
                        }

                        // Export data rows
                        for (int row = dataArea.StartRow; row <= dataArea.EndRow; row++)
                        {
                            WriteCsvLine(sheet.Cells, row, dataArea.StartColumn, dataArea.EndColumn, writer);
                        }
                    }

                    Console.WriteLine($"Pivot table data exported successfully to '{outputCsv}'.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during export:");
                Console.WriteLine(ex.Message);
            }
        }

        private static void WriteCsvLine(Cells cells, int row, int startCol, int endCol, StreamWriter writer)
        {
            string[] values = new string[endCol - startCol + 1];
            for (int col = startCol; col <= endCol; col++)
            {
                Cell cell = cells[row, col];
                string text = cell?.StringValue ?? string.Empty;
                values[col - startCol] = EscapeCsv(text);
            }
            writer.WriteLine(string.Join(",", values));
        }

        private static string EscapeCsv(string field)
        {
            if (field.Contains("\""))
                field = field.Replace("\"", "\"\"");

            bool mustQuote = field.Contains(",") || field.Contains("\"") || field.Contains("\r") || field.Contains("\n");
            if (mustQuote)
                field = $"\"{field}\"";

            return field;
        }

        private static void CreateSampleWorkbookWithPivot(string filePath)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Populate sample data
                cells["A1"].PutValue("Fruit");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");

                string[] fruits = { "Grape", "Blueberry", "Kiwi", "Cherry" };
                int[] years = { 2020, 2021 };
                int row = 1;
                Random rnd = new Random();

                foreach (int year in years)
                {
                    foreach (string fruit in fruits)
                    {
                        cells[row, 0].PutValue(fruit);
                        cells[row, 1].PutValue(year);
                        cells[row, 2].PutValue(rnd.Next(50, 150));
                        row++;
                    }
                }

                // Add a pivot table using the modern overload
                PivotTableCollection pivots = ws.PivotTables;
                PivotTableCreateOptions options = new PivotTableCreateOptions
                {
                    IsXlsClassic = true // Preserve original behavior
                };
                // The Add method now returns a PivotTable directly
                PivotTable pivot = pivots.Add("=Sheet1!A1:C9", 0, 4, options);

                // Configure fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

                // Refresh and calculate
                pivot.PivotCache?.Refresh();
                pivot.CalculateData();

                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create sample workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
