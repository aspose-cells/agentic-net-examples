using System;
using Aspose.Cells;
using Aspose.Cells.Tables; // For ListObject

namespace AsposeCellsTableDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Get the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data.
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["B1"].PutValue("Name");
                worksheet.Cells["C1"].PutValue("Score");

                worksheet.Cells["A2"].PutValue(1);
                worksheet.Cells["B2"].PutValue("Alice");
                worksheet.Cells["C2"].PutValue(85);

                worksheet.Cells["A3"].PutValue(2);
                worksheet.Cells["B3"].PutValue("Bob");
                worksheet.Cells["C3"].PutValue(92);

                worksheet.Cells["A4"].PutValue(3);
                worksheet.Cells["B4"].PutValue("Charlie");
                worksheet.Cells["C4"].PutValue(78);

                worksheet.Cells["A5"].PutValue(4);
                worksheet.Cells["B5"].PutValue("Diana");
                worksheet.Cells["C5"].PutValue(90);

                // Add a ListObject (table) to the worksheet.
                // The Add method returns the index of the newly created table.
                int tableIndex = worksheet.ListObjects.Add("MyCustomTable", "A1:C5", true);
                ListObject table = worksheet.ListObjects[tableIndex];

                // Save the workbook.
                string outputPath = "CustomNamedTable.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Table '{table.DisplayName}' created on worksheet '{worksheet.Name}' covering range {table.DataRange.RefersTo}.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}