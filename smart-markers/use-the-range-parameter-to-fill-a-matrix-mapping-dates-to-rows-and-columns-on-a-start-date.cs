// Title: Generate a 7‑day date matrix with row and column headers and day‑difference values using Aspose.Cells Range in C#
// Common Searches: how to build a date matrix in Excel with Aspose.Cells C# | Aspose.Cells C# fill range with dates as row and column headers | calculate day difference between dates in an Excel grid using Aspose.Cells | apply bold light blue style to header row and column with Aspose.Cells | auto fit columns after populating a matrix with Aspose.Cells C#
// Tags: Aspose.Cells range fill date headers | C# create Excel date matrix | Aspose.Cells compute day differences | header formatting Aspose.Cells | adjust column width Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// The example determines a start date (from arguments or today), creates a 7‑day square matrix in a new workbook, uses a Range to write date strings as column and row headers, fills each intersecting cell with the day difference between the corresponding dates, applies a bold light‑blue style to the header row and column, auto‑fits all columns, and saves the result as DateMatrix.xlsx.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Determine the start date (argument or today)
            DateTime startDate;
            if (args.Length > 0 && DateTime.TryParse(args[0], out DateTime parsedDate))
            {
                startDate = parsedDate;
            }
            else
            {
                startDate = DateTime.Today;
            }

            // Define matrix size (7‑day square)
            const int days = 7;                     // rows and columns (excluding headers)
            int totalRows = days + 1;               // +1 for the header row
            int totalCols = days + 1;               // +1 for the header column

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Create a Range that covers the whole matrix area (headers + data)
            Aspose.Cells.Range matrixRange = worksheet.Cells.CreateRange(0, 0, totalRows, totalCols);

            // Fill the first row (column headers) with dates
            for (int col = 1; col < totalCols; col++)
            {
                DateTime colDate = startDate.AddDays(col - 1);
                matrixRange[0, col].PutValue(colDate.ToString("yyyy-MM-dd"));
            }

            // Fill the first column (row headers) with dates
            for (int row = 1; row < totalRows; row++)
            {
                DateTime rowDate = startDate.AddDays(row - 1);
                matrixRange[row, 0].PutValue(rowDate.ToString("yyyy-MM-dd"));
            }

            // Fill the data cells with day differences
            for (int row = 1; row < totalRows; row++)
            {
                for (int col = 1; col < totalCols; col++)
                {
                    DateTime rowDate = startDate.AddDays(row - 1);
                    DateTime colDate = startDate.AddDays(col - 1);
                    int dayDifference = (colDate - rowDate).Days;
                    matrixRange[row, col].PutValue(dayDifference);
                }
            }

            // Apply a simple style to the header row and column
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightBlue;
            headerStyle.Pattern = BackgroundType.Solid;

            // Header row (A1 to G1, excluding the top‑left corner)
            Aspose.Cells.Range headerRow = worksheet.Cells.CreateRange(0, 1, 1, days);
            headerRow.ApplyStyle(headerStyle, new StyleFlag { FontBold = true, CellShading = true });

            // Header column (A2 to A8)
            Aspose.Cells.Range headerColumn = worksheet.Cells.CreateRange(1, 0, days, 1);
            headerColumn.ApplyStyle(headerStyle, new StyleFlag { FontBold = true, CellShading = true });

            // Auto‑fit all columns so the dates are fully visible
            for (int i = 0; i < totalCols; i++)
            {
                worksheet.AutoFitColumn(i);
            }

            // Save the workbook
            const string outputFile = "DateMatrix.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook successfully saved to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
