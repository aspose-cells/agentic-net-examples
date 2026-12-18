// Title: Import a sliced portion of a C# Order array into an Excel worksheet using Aspose.Cells ImportCustomObjects
// Common Searches: c# import a range of objects into Excel with Aspose.Cells | using C# 8 range operator to slice an array for Aspose.Cells import | how to write object array subset to Excel with header using Aspose.Cells | Aspose.Cells ImportCustomObjects example with array slice and field names | smart markers array slicing tutorial for Excel export in C#
// Tags: ImportCustomObjects array slice | C# 8 range syntax Aspose.Cells | Excel export custom objects with header | smart markers array slicing | ImportTableOptions field name header

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsArraySliceImport
{
    // Simple POCO representing an order
    // The example creates an Order[] array, extracts a subset using C# 8 range syntax (orders[1..3]), and imports that slice into the first worksheet of a new workbook with a header row by configuring ImportTableOptions.IsFieldNameShown. The workbook is saved as SubsetImport.xlsx, demonstrating how to use Aspose.Cells ImportCustomObjects for array slicing in C#.
    public class Order
    {
        public int Quantity { get; set; }
        // Additional fields can be added if needed (e.g., Id, ProductName, Price, etc.)
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare source data – an array of Order objects
                // -----------------------------------------------------------------
                Order[] orders = new Order[]
                {
                    new Order { Quantity = 10 },
                    new Order { Quantity = 20 },
                    new Order { Quantity = 30 },
                    new Order { Quantity = 40 },
                    new Order { Quantity = 50 }
                };

                // -----------------------------------------------------------------
                // 2. Use C# 8.0 range (slice) syntax to obtain a subset.
                //    The range 1..3 selects elements with indexes 1 and 2
                //    (i.e., the 2nd and 3rd orders).
                // -----------------------------------------------------------------
                Order[] subset = orders[1..3]; // contains orders[1] and orders[2]

                // -----------------------------------------------------------------
                // 3. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "OrderQuantities";

                // -----------------------------------------------------------------
                // 4. Import the subset into the worksheet.
                //    Use ImportTableOptions to specify that the property name
                //    ("Quantity") should be written as a header in the first row.
                // -----------------------------------------------------------------
                var importOptions = new ImportTableOptions
                {
                    IsFieldNameShown = true // write header
                };
                // ImportCustomObjects(object[] customObjects, int firstRow, int firstColumn, ImportTableOptions options)
                sheet.Cells.ImportCustomObjects(subset, 0, 0, importOptions);

                // -----------------------------------------------------------------
                // 5. Save the workbook to disk.
                // -----------------------------------------------------------------
                const string outputPath = "SubsetImport.xlsx";

                // Ensure the directory exists (prevents FileNotFoundException on save)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully imported {subset.Length} orders to \"{outputPath}\".");
                Console.WriteLine("First few cells after import:");
                // Row 0 contains the header, rows 1..subset.Length contain data
                for (int row = 0; row <= subset.Length; row++)
                {
                    Console.WriteLine($"Row {row + 1}: {sheet.Cells[row, 0].StringValue}");
                }
            }
            catch (Exception ex)
            {
                // Any unexpected error will be reported here.
                Console.Error.WriteLine("An error occurred while importing the array slice:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
