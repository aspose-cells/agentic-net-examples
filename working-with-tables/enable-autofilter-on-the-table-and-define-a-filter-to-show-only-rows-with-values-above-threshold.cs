// Title: Enable AutoFilter on a worksheet table and show rows where Score exceeds a threshold using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# enable auto filter on a range and filter numeric column | C# filter rows where Score column > 50 using Aspose.Cells AutoFilter | Apply numeric criteria to a worksheet column with Aspose.Cells .NET | Set AutoFilter range and filter by threshold in Aspose.Cells workbook | Save filtered Excel file after applying AutoFilter with Aspose.Cells C#
// Tags: auto-filter range Aspose.Cells C# | numeric column filter Aspose.Cells | filter rows by threshold Aspose.Cells | apply criteria filter Aspose.Cells worksheet | save filtered workbook Aspose.Cells

using System;
using Aspose.Cells;

namespace AutoFilterExample
{
    // The example creates a new workbook, builds a two‑column table (ID and Score) with ten rows, defines the AutoFilter range (A1:B11), applies a numeric filter to display only rows where the Score column is greater than a specified threshold, and saves the filtered result to 'FilteredResult.xlsx'.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // -------------------------------------------------
                // 1. Populate sample data (a simple table)
                // -------------------------------------------------
                // Header row
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Score");

                // Data rows (10 rows with incremental scores)
                for (int i = 0; i < 10; i++)
                {
                    // ID column (1‑based)
                    cells[i + 1, 0].PutValue(i + 1);
                    // Score column (10, 20, ..., 100)
                    cells[i + 1, 1].PutValue((i + 1) * 10);
                }

                // -------------------------------------------------
                // 2. Enable Auto‑Filter on the table range
                // -------------------------------------------------
                // Define the range that contains the table (including header)
                // A1:B11 covers the header row plus the 10 data rows
                worksheet.AutoFilter.Range = "A1:B11";

                // -------------------------------------------------
                // 3. Apply a filter to show only rows where Score > threshold
                // -------------------------------------------------
                double threshold = 50.0;

                // Use Filter method with a criteria string that includes the operator
                worksheet.AutoFilter.Filter(1, ">" + threshold);

                // -------------------------------------------------
                // 4. Save the workbook to a file
                // -------------------------------------------------
                string outputPath = "FilteredResult.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Auto‑filter applied: showing rows where Score > {threshold}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
