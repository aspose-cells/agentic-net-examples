using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsTableWithFilter
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data in the range A1:C10
                // Header row
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["B1"].PutValue("Name");
                worksheet.Cells["C1"].PutValue("Score");

                // Data rows (2..10)
                for (int row = 2; row <= 10; row++)
                {
                    worksheet.Cells[row - 1, 0].PutValue(row - 1);                     // ID
                    worksheet.Cells[row - 1, 1].PutValue($"Student {row - 1}");      // Name
                    worksheet.Cells[row - 1, 2].PutValue(50 + (row - 2) * 5);        // Score
                }

                // Define the table (ListObject) covering A1:C10
                // Parameters: startRow, startColumn, endRow, endColumn, hasHeaders
                int listObjectIndex = worksheet.ListObjects.Add(0, 0, 9, 2, true);
                ListObject table = worksheet.ListObjects[listObjectIndex];

                // Enable filter buttons on the header row via the table's AutoFilter
                if (table.AutoFilter != null)
                {
                    table.AutoFilter.ShowFilterButton = true;
                }

                // Optional: give the table a name
                table.DisplayName = "StudentScores";

                // Save the workbook
                string outputPath = "TableWithFilter.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("A table has been created from range A1:C10 with filter buttons enabled on the header row.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}