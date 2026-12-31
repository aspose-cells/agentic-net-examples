using System;
using System.Collections.Generic;
using System.Drawing;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace RangeMappingDemo
{
    // Simple data class to be mapped to the worksheet
    public class Person
    {
        public string Name { get; set; } = string.Empty;
        public int Age { get; set; }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Prepare a collection of objects to map
                List<Person> people = new List<Person>
                {
                    new Person { Name = "Alice", Age = 30 },
                    new Person { Name = "Bob", Age = 25 },
                    new Person { Name = "Charlie", Age = 35 },
                    new Person { Name = "Diana", Age = 28 }
                };

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "People";

                // Define the top‑left cell of the target block (A2) – zero‑based indices: row 1, column 0
                int startRow = 1;   // Row 2 in Excel (A2)
                int startColumn = 0; // Column A

                // Determine the size of the block: rows = number of objects, columns = 2 (Name, Age)
                int rowCount = people.Count;
                int columnCount = 2;

                // Build the address of the target range (e.g., A2:B5)
                string address = $"A{startRow + 1}:{(char)('A' + columnCount - 1)}{startRow + rowCount}";
                AsposeRange targetRange = workbook.Worksheets.CreateRange(address, 0);

                // Optional: set a header row above the data block
                worksheet.Cells["A1"].PutValue("Name");
                worksheet.Cells["B1"].PutValue("Age");
                // Apply a simple style to the header
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = Color.LightGray;
                headerStyle.Pattern = BackgroundType.Solid;
                worksheet.Cells["A1:B1"].SetStyle(headerStyle);

                // Map each Person object to a row inside the range
                for (int i = 0; i < people.Count; i++)
                {
                    int rowIndex = startRow + i;
                    int nameCol = startColumn;       // Column A
                    int ageCol = startColumn + 1;    // Column B

                    worksheet.Cells[rowIndex, nameCol].PutValue(people[i].Name);
                    worksheet.Cells[rowIndex, ageCol].PutValue(people[i].Age);
                }

                // Apply a border around the entire data block using the Range object
                Style borderStyle = workbook.CreateStyle();
                borderStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                borderStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
                borderStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
                borderStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;
                targetRange.SetStyle(borderStyle);

                // Save the workbook to a file
                string outputPath = "PeopleRangeMapping.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}