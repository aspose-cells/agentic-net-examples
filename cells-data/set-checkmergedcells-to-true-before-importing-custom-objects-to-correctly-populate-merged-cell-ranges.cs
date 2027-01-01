// Title: Import a list of custom objects into a worksheet with a merged header using Aspose.Cells for .NET (CheckMergedCells enabled)
// Common Searches: Aspose.Cells C# import custom object array into worksheet with merged header | Set CheckMergedCells true when using ImportCustomObjects in .NET | How to preserve merged cells while importing data with Aspose.Cells | Import list of POCOs into Excel file respecting existing merged cells Aspose.Cells | C# example for ImportCustomObjects with ImportTableOptions CheckMergedCells
// Tags: ImportCustomObjects with ImportTableOptions | CheckMergedCells option Aspose.Cells | merged header Excel export C# | custom object array to worksheet Aspose.Cells | disable field name row Aspose.Cells import

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

// The example creates a workbook, merges the first row to form a header, converts a List<Person> into a two‑dimensional object array, configures ImportTableOptions with CheckMergedCells = true and IsFieldNameShown = false, imports the data starting at row 1, column 0, and saves the result as MergedImportDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // -----------------------------------------------------------------
            // 2. Merge the first row (A1:B1) – this will be used as a header.
            // -----------------------------------------------------------------
            // Parameters: firstRow, firstColumn, totalRows, totalColumns
            sheet.Cells.Merge(0, 0, 1, 2);
            sheet.Cells[0, 0].PutValue("People");   // merged header text

            // -----------------------------------------------------------------
            // 3. Prepare a collection of custom objects.
            // -----------------------------------------------------------------
            List<Person> people = new List<Person>
            {
                new Person { Name = "Alice", Age = 30 },
                new Person { Name = "Bob",   Age = 25 },
                new Person { Name = "Carol", Age = 28 }
            };

            // Convert the list to a two‑dimensional object array.
            // Rows = number of objects, Columns = number of properties we want to export.
            object[,] data = new object[people.Count, 2];
            for (int i = 0; i < people.Count; i++)
            {
                data[i, 0] = people[i].Name;
                data[i, 1] = people[i].Age;
            }

            // -----------------------------------------------------------------
            // 4. Configure ImportTableOptions.
            //    Setting CheckMergedCells = true tells the importer to honour
            //    any merged cells that already exist in the worksheet.
            // -----------------------------------------------------------------
            ImportTableOptions importOptions = new ImportTableOptions
            {
                // The merged header created in step 2 will be respected.
                CheckMergedCells = true,

                // Show field names (column headers) – we already have a merged header,
                // so we set this to false to avoid a second header row.
                IsFieldNameShown = false
            };

            // -----------------------------------------------------------------
            // 5. Import the custom objects into the worksheet.
            //    Correct parameter order: data, firstRow, firstColumn, options.
            // -----------------------------------------------------------------
            int rowsImported = sheet.Cells.ImportCustomObjects(data, 1, 0, importOptions);
            Console.WriteLine($"{rowsImported} rows of custom objects imported.");

            // -----------------------------------------------------------------
            // 6. Save the workbook.
            // -----------------------------------------------------------------
            string outFile = "MergedImportDemo.xlsx";

            // Ensure the directory exists before saving.
            string outDir = Path.GetDirectoryName(outFile);
            if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
            {
                Directory.CreateDirectory(outDir);
            }

            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    // Simple POCO representing a custom object.
    public class Person
    {
        public string Name { get; set; } = string.Empty;
        public int Age { get; set; }
    }
}
