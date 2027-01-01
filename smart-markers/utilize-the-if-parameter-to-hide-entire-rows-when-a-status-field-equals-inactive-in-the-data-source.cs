// Title: C# example: Hide Excel rows where the Status column equals 'Inactive' using Aspose.Cells
// Common Searches: how to hide Excel rows with a specific cell value using Aspose.Cells in C# | Aspose.Cells hide rows where status column is Inactive | C# programmatically hide rows based on Status field in an .xlsx file | using Cells.HideRow to filter out inactive records in Aspose.Cells | Aspose.Cells hide rows conditionally without smart markers
// Tags: Aspose.Cells Cells.HideRow method | hide rows based on cell value Aspose.Cells | C# hide Excel rows programmatically | filter rows by status column Aspose.Cells | conditional row visibility in .xlsx using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace HideRowsByStatus
{
    // The sample loads an Excel workbook, locates the 'Status' column, iterates through each data row, and hides any row whose status value equals 'Inactive' (case‑insensitive) by calling Cells.HideRow. It then saves the modified workbook, creating a sample file with example data if the input file does not exist.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Ensure the Aspose.Cells license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            // Create a sample workbook if the input file does not exist
            if (!File.Exists(inputPath))
            {
                CreateSampleWorkbook(inputPath);
                Console.WriteLine($"Sample workbook created at '{Path.GetFullPath(inputPath)}'.");
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0]; // work with the first worksheet

                // Find the column index of the "Status" header (case‑insensitive)
                int statusColumnIndex = FindColumnIndex(sheet, "Status");
                if (statusColumnIndex == -1)
                {
                    Console.WriteLine("The worksheet does not contain a column named 'Status'.");
                    return;
                }

                // Iterate over data rows (starting from row 1, because row 0 is header)
                int totalRows = sheet.Cells.MaxDataRow; // last row that contains data
                for (int row = 1; row <= totalRows; row++)
                {
                    // Retrieve the cell value in the Status column
                    Cell statusCell = sheet.Cells[row, statusColumnIndex];
                    string statusValue = statusCell.StringValue?.Trim();

                    // Hide the row if the status equals "Inactive" (case‑insensitive)
                    if (string.Equals(statusValue, "Inactive", StringComparison.OrdinalIgnoreCase))
                    {
                        // Use Cells.HideRow to hide the entire row (compatible with all Aspose.Cells versions)
                        sheet.Cells.HideRow(row);
                        Console.WriteLine($"Row {row + 1} hidden (Status = Inactive).");
                    }
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with hidden rows at '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook: {ex.Message}");
            }
        }

        private static int FindColumnIndex(Worksheet sheet, string headerName)
        {
            int maxColumn = sheet.Cells.MaxDataColumn;
            for (int col = 0; col <= maxColumn; col++)
            {
                Cell headerCell = sheet.Cells[0, col];
                if (string.Equals(headerCell.StringValue?.Trim(), headerName, StringComparison.OrdinalIgnoreCase))
                {
                    return col;
                }
            }
            return -1;
        }

        /// <summary>
        /// Creates a simple workbook with a header row and a few sample data rows.
        /// The "Status" column contains both "Active" and "Inactive" values.
        /// </summary>
        private static void CreateSampleWorkbook(string path)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Header row
                ws.Cells[0, 0].PutValue("ID");
                ws.Cells[0, 1].PutValue("Name");
                ws.Cells[0, 2].PutValue("Status");

                // Sample data
                ws.Cells[1, 0].PutValue(1);
                ws.Cells[1, 1].PutValue("Alice");
                ws.Cells[1, 2].PutValue("Active");

                ws.Cells[2, 0].PutValue(2);
                ws.Cells[2, 1].PutValue("Bob");
                ws.Cells[2, 2].PutValue("Inactive");

                ws.Cells[3, 0].PutValue(3);
                ws.Cells[3, 1].PutValue("Charlie");
                ws.Cells[3, 2].PutValue("Active");

                ws.Cells[4, 0].PutValue(4);
                ws.Cells[4, 1].PutValue("Diana");
                ws.Cells[4, 2].PutValue("Inactive");

                // Auto‑fit columns for readability
                ws.AutoFitColumns();

                wb.Save(path);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating sample workbook: {ex.Message}");
            }
        }
    }
}
