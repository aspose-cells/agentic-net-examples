using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsICellsDataTableDemo
{
    // Simple POCO that matches the columns we will query
    public class Person
    {
        public int Id { get; set; }
        public string Name { get; set; }
        public int Age { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare sample data (simulating a database query result)
                // -----------------------------------------------------------------
                List<Person> people = new List<Person>
                {
                    new Person { Id = 1, Name = "John Doe",   Age = 30 },
                    new Person { Id = 2, Name = "Jane Smith", Age = 25 },
                    new Person { Id = 3, Name = "Sam Brown",  Age = 35 }
                };

                // -----------------------------------------------------------------
                // 2. Create a new workbook and obtain the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();                     // Create a new workbook
                Worksheet sheet = workbook.Worksheets[0];               // Get the first worksheet

                // -----------------------------------------------------------------
                // 3. Build an ICellsDataTable from the IEnumerable<Person>
                // -----------------------------------------------------------------
                CellsDataTableFactory factory = workbook.CellsDataTableFactory;
                ICellsDataTable cellsDataTable = factory.GetInstance(people);

                // -----------------------------------------------------------------
                // 4. Import the ICellsDataTable into the worksheet starting at row 0, column 0
                // -----------------------------------------------------------------
                ImportTableOptions importOptions = new ImportTableOptions
                {
                    IsFieldNameShown = true   // Write the property names (Id, Name, Age) as the header row
                };

                int rowsImported = sheet.Cells.ImportData(cellsDataTable, 0, 0, importOptions);
                Console.WriteLine($"{rowsImported} rows imported into the worksheet.");

                // -----------------------------------------------------------------
                // 5. Save the workbook to disk
                // -----------------------------------------------------------------
                const string outputFileName = "PeopleReport.xlsx";
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), outputFileName);
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }

            // Keep console window open when run from IDE
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }
    }
}