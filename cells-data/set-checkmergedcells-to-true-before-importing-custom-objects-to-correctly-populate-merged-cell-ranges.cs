using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace AsposeCellsGridDesktopImportDemo
{
    // Simple POCO class to be imported
    public class Person
    {
        public string Name { get; set; }
        public int Age { get; set; }
        public string City { get; set; }

        public Person(string name, int age, string city)
        {
            Name = name;
            Age = age;
            City = city;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Prepare some merged cells manually (A1:C3)
                // Merge rows 0-2 and columns 0-2 (A1:C3)
                worksheet.Cells.Merge(0, 0, 2, 2);

                // 3. Create a list of custom objects to import
                List<Person> people = new List<Person>
                {
                    new Person("Alice", 30, "New York"),
                    new Person("Bob", 25, "London"),
                    new Person("Charlie", 35, "Sydney")
                };

                // Convert List<Person> to object[] required by ImportCustomObjects
                object[] customObjects = people.ToArray();

                // 4. Configure import options
                ImportTableOptions importOptions = new ImportTableOptions
                {
                    // Enable checking of merged cells so that merged ranges are populated correctly
                    CheckMergedCells = true,

                    // Show field names (property names) in the first row
                    IsFieldNameShown = true,

                    // Do not insert new rows; import into the existing range
                    InsertRows = false
                };

                // 5. Import the custom objects starting at cell A1 (row 0, column 0)
                // The method returns the number of rows imported
                int rowsImported = worksheet.Cells.ImportCustomObjects(customObjects, 0, 0, importOptions);

                Console.WriteLine($"Rows imported: {rowsImported}");

                // 6. Verify merged cell content
                // The merged region A1:C3 should now contain the first object's Name ("Alice")
                string mergedCellValue = worksheet.Cells[0, 0].StringValue;
                Console.WriteLine($"Value in merged cell A1 (should be 'Alice'): {mergedCellValue}");

                // 7. Save the workbook to an XLSX file
                string outputPath = "CustomObjectsImportWithMergedCells.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}