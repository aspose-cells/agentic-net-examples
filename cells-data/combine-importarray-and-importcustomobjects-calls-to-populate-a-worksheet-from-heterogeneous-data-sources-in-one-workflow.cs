using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace CombinedImportDemo
{
    // Simple POCO class that will be imported via ImportCustomObjects
    public class Person
    {
        public string Name { get; set; }
        public int Age { get; set; }
        public double Salary { get; set; }

        public Person(string name, int age, double salary)
        {
            Name = name;
            Age = age;
            Salary = salary;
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
                Cells cells = worksheet.Cells;

                // -----------------------------------------------------------------
                // 2. Import a two‑dimensional array (heterogeneous data source #1)
                // -----------------------------------------------------------------
                // Prepare a 2D object array. The first row will be column headers.
                object[,] arrayData = new object[,]
                {
                    { "Product", "Quantity", "Price" },
                    { "Apple", 10, 0.5 },
                    { "Banana", 20, 0.3 },
                    { "Cherry", 15, 1.2 }
                };

                // Manual import because older Aspose.Cells versions may not support ImportArray(object[,])
                int rowsImportedFromArray = arrayData.GetLength(0);
                int cols = arrayData.GetLength(1);
                for (int r = 0; r < rowsImportedFromArray; r++)
                {
                    for (int c = 0; c < cols; c++)
                    {
                        cells[r, c].PutValue(arrayData[r, c]);
                    }
                }
                Console.WriteLine($"Imported {rowsImportedFromArray} rows from the 2D array.");

                // -----------------------------------------------------------------
                // 3. Import custom objects (heterogeneous data source #2)
                // -----------------------------------------------------------------
                // Create a list of Person objects.
                List<Person> people = new List<Person>
                {
                    new Person("John Smith", 30, 55000),
                    new Person("Emily Davis", 27, 62000),
                    new Person("Michael Brown", 45, 72000)
                };

                // Convert the list to an object array as required by ImportCustomObjects.
                object[] customObjects = people.ToArray();

                // Define import options. Setting IsFieldNameShown = true will write property names as headers.
                ImportTableOptions importOptions = new ImportTableOptions
                {
                    IsFieldNameShown = true
                };

                // ImportCustomObjects signature:
                // int ImportCustomObjects(object[] customObjects, int firstRow, int firstColumn, ImportTableOptions options)
                // We'll start after the array data, leaving one empty row for visual separation.
                int startRowForObjects = rowsImportedFromArray + 2; // zero‑based index
                int rowsImportedFromObjects = cells.ImportCustomObjects(customObjects, startRowForObjects, 0, importOptions);
                Console.WriteLine($"Imported {rowsImportedFromObjects} rows from custom objects.");

                // -----------------------------------------------------------------
                // 4. Save the workbook to verify the combined import
                // -----------------------------------------------------------------
                string outputPath = "CombinedImportDemo.xlsx";

                // Ensure the directory exists to avoid FileNotFoundException
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output full exception details for debugging
                Console.WriteLine("An error occurred during the import workflow:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}