using System;
using System.IO;
using Aspose.Cells;

namespace DynamicNamedRangeDemo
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
                sheet.Name = "DataSheet";

                // Populate column A with sample data (some empty rows included)
                string[] sampleData = new string[]
                {
                    "Header",
                    "Item 1",
                    "Item 2",
                    "Item 3",
                    "",          // intentional empty row
                    "Item 4",
                    "Item 5",
                    "",          // another empty row
                    "Item 6"
                };

                for (int i = 0; i < sampleData.Length; i++)
                {
                    sheet.Cells[i, 0].PutValue(sampleData[i]); // Column A = index 0
                }

                // Define a dynamic named range using OFFSET and COUNTA.
                // The formula expands from A1 down to the last non‑empty cell in column A.
                string sheetName = sheet.Name;
                string formula = $"=OFFSET({sheetName}!$A$1,0,0,COUNTA({sheetName}!$A:$A),1)";

                // Add the named range to the workbook's Names collection
                NameCollection names = workbook.Worksheets.Names;
                int nameIndex = names.Add("DynamicRangeA");          // create the name
                Name dynamicName = names[nameIndex];
                dynamicName.RefersTo = formula;                     // set the formula

                // Retrieve the range by name; fully qualify to avoid conflict with System.Range
                Aspose.Cells.Range dynamicRange = workbook.Worksheets.GetRangeByName("DynamicRangeA");

                // Output some information about the dynamic range
                Console.WriteLine($"Dynamic range address: {dynamicRange.RefersTo}");
                Console.WriteLine($"First row index (0‑based): {dynamicRange.FirstRow}");
                Console.WriteLine($"First column index (0‑based): {dynamicRange.FirstColumn}");
                Console.WriteLine($"Row count: {dynamicRange.RowCount}");
                Console.WriteLine($"Column count: {dynamicRange.ColumnCount}");

                // Write a value into the cell just below the dynamic range
                int nextRow = dynamicRange.FirstRow + dynamicRange.RowCount;
                sheet.Cells[nextRow, 0].PutValue("Next Item");

                // Save the workbook
                string outputPath = "DynamicNamedRange.xlsx";
                try
                {
                    // Ensure the directory exists
                    string directory = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                    if (!Directory.Exists(directory))
                    {
                        Directory.CreateDirectory(directory);
                    }

                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to {outputPath}");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Error saving workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}