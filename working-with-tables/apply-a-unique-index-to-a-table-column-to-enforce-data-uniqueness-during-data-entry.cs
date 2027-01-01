using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace UniqueIndexDemo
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

                // Populate sample data with a header row
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["B1"].PutValue("Name");
                worksheet.Cells["C1"].PutValue("Quantity");

                worksheet.Cells["A2"].PutValue(1);
                worksheet.Cells["B2"].PutValue("Apple");
                worksheet.Cells["C2"].PutValue(10);

                worksheet.Cells["A3"].PutValue(2);
                worksheet.Cells["B3"].PutValue("Banana");
                worksheet.Cells["C3"].PutValue(20);

                worksheet.Cells["A4"].PutValue(3);
                worksheet.Cells["B4"].PutValue("Cherry");
                worksheet.Cells["C4"].PutValue(30);

                // Define the range that will become a table (including header)
                int firstRow = 0;      // zero‑based index for row 1 (A1)
                int firstColumn = 0;   // zero‑based index for column A
                int totalRows = 4;     // header + 3 data rows
                int totalColumns = 3;  // ID, Name, Quantity

                // Add a ListObject (Excel table) to the worksheet.
                // The Add method returns the index of the newly added table.
                int tableIndex = worksheet.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, true);
                ListObject table = worksheet.ListObjects[tableIndex];

                table.DisplayName = "ProductsTable";
                table.ShowHeaderRow = true;
                table.ShowTableStyleFirstColumn = false;
                table.ShowTableStyleLastColumn = false;
                table.ShowTableStyleRowStripes = true;
                table.ShowTableStyleColumnStripes = false;

                // Enforce uniqueness on the "ID" column (first column of the table)
                try
                {
                    // In newer versions ListColumn.Unique exists; in older versions use SetUnique.
                    var idColumn = table.ListColumns[0];
                    // Attempt to set via property if available
                    var uniqueProp = idColumn.GetType().GetProperty("Unique");
                    if (uniqueProp != null && uniqueProp.CanWrite)
                    {
                        uniqueProp.SetValue(idColumn, true);
                    }
                    else
                    {
                        // Fallback to SetUnique method if property is absent
                        var setUniqueMethod = idColumn.GetType().GetMethod("SetUnique");
                        setUniqueMethod?.Invoke(idColumn, new object[] { true });
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Warning: Unable to enforce uniqueness on the ID column.");
                    Console.WriteLine(ex.Message);
                }

                // Save the workbook
                string outputPath = "UniqueIndexDemo.xlsx";

                // Ensure the directory exists before saving
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The 'ID' column of the table now has a unique index enforced (if supported).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}