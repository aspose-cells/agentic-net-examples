using System;
using Aspose.Cells;
using Aspose.Cells.Tables; // Required for ListObject

namespace AsposeCellsListObjectDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Populate sample data (including a header row)
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["C1"].PutValue("Score");

                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["C2"].PutValue(85);

                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Bob");
                sheet.Cells["C3"].PutValue(92);

                sheet.Cells["A4"].PutValue(3);
                sheet.Cells["B4"].PutValue("Charlie");
                sheet.Cells["C4"].PutValue(78);

                // Define the range that will become the ListObject (table)
                int firstRow = 0;      // zero‑based index, row 1 in Excel
                int firstColumn = 0;   // column A
                int totalRows = 4;     // header + 3 data rows
                int totalColumns = 3;  // ID, Name, Score

                // Add the ListObject (table) to the worksheet.
                // The last parameter 'true' indicates that the range has a header row.
                int listObjectIndex = sheet.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, true);
                ListObject listObject = sheet.ListObjects[listObjectIndex];

                // Note: The header row is automatically shown when the ListObject is created with a header.
                // If you need to apply a predefined style, you can set the TableStyle property (available in newer versions).
                // For compatibility, this example skips style application.

                // Save the workbook to verify the result
                string outputPath = "ListObjectHeaderEnabled.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}