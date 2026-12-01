// Title: Create a monthly sales summary worksheet by grouping dates with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells group rows by year and month to calculate total sales | How to add a summary sheet with month‑wise sales totals using Aspose.Cells | Aspose.Cells format total sales column as currency and auto‑fit columns in C# | Export Excel range to DataTable and aggregate sales by month with Aspose.Cells | Generate month name column in an Aspose.Cells summary worksheet
// Tags: group data by month and year Aspose.Cells | add aggregated sales worksheet Aspose.Cells | apply currency number format Aspose.Cells | auto‑fit column widths Aspose.Cells | export worksheet range to DataTable Aspose.Cells

using System;
using System.Data;
using System.IO;
using System.Linq;
using Aspose.Cells;

// The example loads a source Excel workbook, exports its used range to a DataTable, validates the presence of "Date" and "Sales" columns, groups records by year and month, computes total sales per month, creates a new "Summary" worksheet, writes headers and aggregated values (including a month name column), formats the total sales column as currency, auto‑fits all columns, and saves the workbook as a new file.
class Program
{
    static void Main(string[] args)
    {
        // Define input and output file paths
        string inputPath = "sales_data.xlsx";
        string outputPath = "sales_summary.xlsx";

        try
        {
            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Load the workbook containing raw sales data
            Workbook sourceWorkbook = new Workbook(inputPath);
            Worksheet sourceSheet = sourceWorkbook.Worksheets[0];

            // Determine the used range
            int maxRow = sourceSheet.Cells.MaxDataRow;
            int maxCol = sourceSheet.Cells.MaxDataColumn;

            // Export the used range to a DataTable (including column names)
            DataTable salesTable = sourceSheet.Cells.ExportDataTable(0, 0, maxRow + 1, maxCol + 1, true);

            // Validate required columns
            if (!salesTable.Columns.Contains("Date") || !salesTable.Columns.Contains("Sales"))
            {
                Console.Error.WriteLine("Error: The source worksheet must contain columns named \"Date\" and \"Sales\".");
                return;
            }

            // Perform grouping by Year and Month
            var summary = salesTable.AsEnumerable()
                .Select(row =>
                {
                    // Attempt to get a DateTime value from the "Date" column
                    DateTime dateValue;
                    object rawDate = row["Date"];
                    if (rawDate is DateTime dt)
                    {
                        dateValue = dt;
                    }
                    else if (DateTime.TryParse(Convert.ToString(rawDate), out DateTime parsed))
                    {
                        dateValue = parsed;
                    }
                    else
                    {
                        // If parsing fails, use a sentinel value (will be filtered out later)
                        dateValue = DateTime.MinValue;
                    }

                    // Get sales amount as double
                    double salesAmount = 0;
                    object rawSales = row["Sales"];
                    if (rawSales is double d)
                    {
                        salesAmount = d;
                    }
                    else if (double.TryParse(Convert.ToString(rawSales), out double parsedSales))
                    {
                        salesAmount = parsedSales;
                    }

                    return new { Date = dateValue, Sales = salesAmount };
                })
                .Where(x => x.Date != DateTime.MinValue) // Exclude rows with invalid dates
                .GroupBy(x => new { x.Date.Year, x.Date.Month })
                .Select(g => new
                {
                    Year = g.Key.Year,
                    Month = g.Key.Month,
                    MonthName = new DateTime(g.Key.Year, g.Key.Month, 1).ToString("MMMM"),
                    TotalSales = g.Sum(item => item.Sales)
                })
                .OrderBy(x => x.Year)
                .ThenBy(x => x.Month)
                .ToList();

            // Add a new worksheet for the summary
            Worksheet summarySheet = sourceWorkbook.Worksheets.Add("Summary");

            // Write headers
            summarySheet.Cells["A1"].PutValue("Year");
            summarySheet.Cells["B1"].PutValue("Month");
            summarySheet.Cells["C1"].PutValue("Month Name");
            summarySheet.Cells["D1"].PutValue("Total Sales");

            // Apply a bold style to header row
            Style headerStyle = sourceWorkbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            CellArea headerArea = CellArea.CreateCellArea(0, 0, 0, 3);
            summarySheet.Cells.CreateRange(headerArea.StartRow, headerArea.StartColumn, headerArea.EndRow, headerArea.EndColumn).ApplyStyle(headerStyle, new StyleFlag() { FontBold = true });

            // Populate summary data
            int rowIndex = 1; // zero‑based index; row 1 is the second row in the sheet
            foreach (var item in summary)
            {
                summarySheet.Cells[rowIndex, 0].PutValue(item.Year);
                summarySheet.Cells[rowIndex, 1].PutValue(item.Month);
                summarySheet.Cells[rowIndex, 2].PutValue(item.MonthName);
                summarySheet.Cells[rowIndex, 3].PutValue(item.TotalSales);
                rowIndex++;
            }

            // Format the "Total Sales" column as currency
            Style currencyStyle = sourceWorkbook.CreateStyle();
            currencyStyle.Custom = "$#,##0.00";
            CellArea salesArea = CellArea.CreateCellArea(1, 3, rowIndex - 1, 3);
            summarySheet.Cells.CreateRange(salesArea.StartRow, salesArea.StartColumn, salesArea.EndRow, salesArea.EndColumn).ApplyStyle(currencyStyle, new StyleFlag() { NumberFormat = true });

            // Auto‑fit columns for better readability
            summarySheet.AutoFitColumns();

            // Save the workbook with the summary sheet
            sourceWorkbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Success: Summary workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An unexpected error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
