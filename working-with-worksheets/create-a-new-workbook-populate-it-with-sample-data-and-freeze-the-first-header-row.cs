using System;
using Aspose.Cells;

namespace AsposeCellsFreezeHeaderDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate header row
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["B1"].PutValue("Name");
                worksheet.Cells["C1"].PutValue("Score");

                // Populate some sample data rows
                worksheet.Cells["A2"].PutValue(1);
                worksheet.Cells["B2"].PutValue("John");
                worksheet.Cells["C2"].PutValue(85);

                worksheet.Cells["A3"].PutValue(2);
                worksheet.Cells["B3"].PutValue("Alice");
                worksheet.Cells["C3"].PutValue(92);

                worksheet.Cells["A4"].PutValue(3);
                worksheet.Cells["B4"].PutValue("Bob");
                worksheet.Cells["C4"].PutValue(78);

                // Freeze the first header row (row 1 in zero‑based index, i.e., split at A2)
                // This keeps row 1 visible while scrolling vertically.
                worksheet.FreezePanes("A2", 1, 0);

                // Save the workbook to a file in the current directory
                string outputPath = "SampleFreezeHeader.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook created and saved successfully to '{outputPath}'.");
                Console.WriteLine("The first header row is frozen.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}