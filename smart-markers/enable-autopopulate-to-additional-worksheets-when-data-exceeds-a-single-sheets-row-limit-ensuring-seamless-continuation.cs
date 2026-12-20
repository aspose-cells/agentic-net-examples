// Title: Populate Excel worksheets with smart markers across multiple sheets when data exceeds the XLSX row limit using Aspose.Cells for C#
// Common Searches: c# Aspose.Cells split smart marker data into multiple worksheets when rows exceed 1,048,576 | how to clone a template sheet and process smart markers per sheet with WorkbookDesigner | auto populate Excel file with more than one million rows using Aspose.Cells smart markers | Aspose.Cells C# example for handling row limit by creating additional worksheets | process specific worksheet with WorkbookDesigner while clearing data source between chunks
// Tags: smart markers multi‑sheet population | WorkbookDesigner process specific worksheet | Aspose.Cells row limit handling | clone template worksheet Aspose.Cells | C# split data into multiple Excel sheets

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace AutoPopulateMultiSheet
{
    // Simple POCO representing a data row
    // The sample generates over a million Person objects, defines a template worksheet with smart markers, and uses WorkbookDesigner to bind each data chunk to the markers. It calculates how many rows fit per sheet, clones the template for subsequent chunks, processes only the current sheet, clears the data source after each iteration, and saves the result as an XLSX workbook containing multiple populated worksheets.
    public class Person
    {
        public string Name { get; set; }
        public int Age { get; set; }

        public Person(string name, int age)
        {
            Name = name;
            Age = age;
        }
    }

    class Program
    {
        // Maximum rows per worksheet for XLSX format
        private const int MaxRowsPerSheet = 1048576;

        // Number of rows used for header (including the row that contains smart markers)
        private const int HeaderRows = 1; // Row 0 for column titles, Row 1 for smart markers

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a large data source that exceeds a single sheet limit
                // -----------------------------------------------------------------
                int totalRows = 1_050_000; // Example: 1,050,000 rows (> 1,048,576)
                List<Person> allPersons = GeneratePersons(totalRows);

                // -----------------------------------------------------------------
                // 2. Create a template workbook containing smart markers
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet templateSheet = workbook.Worksheets[0];
                templateSheet.Name = "Template";

                // Header titles
                templateSheet.Cells["A1"].PutValue("Name");
                templateSheet.Cells["B1"].PutValue("Age");

                // Smart markers – they will be expanded by WorkbookDesigner
                templateSheet.Cells["A2"].PutValue("&=Person.Name");
                templateSheet.Cells["B2"].PutValue("&=Person.Age");

                // -----------------------------------------------------------------
                // 3. Initialize WorkbookDesigner with the template workbook
                // -----------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);

                // -----------------------------------------------------------------
                // 4. Chunk the data and populate each worksheet
                // -----------------------------------------------------------------
                int rowsPerChunk = MaxRowsPerSheet - HeaderRows; // rows that can be written per sheet
                int totalChunks = (int)Math.Ceiling((double)totalRows / rowsPerChunk);

                for (int chunkIndex = 0; chunkIndex < totalChunks; chunkIndex++)
                {
                    try
                    {
                        // Determine the slice of data for this chunk
                        int start = chunkIndex * rowsPerChunk;
                        int count = Math.Min(rowsPerChunk, totalRows - start);
                        List<Person> chunk = allPersons.GetRange(start, count);

                        // Determine which worksheet to use
                        int sheetIndex;
                        if (chunkIndex == 0)
                        {
                            // First chunk uses the original template sheet (index 0)
                            sheetIndex = 0;
                        }
                        else
                        {
                            // Clone the template sheet for subsequent chunks
                            sheetIndex = workbook.Worksheets.AddCopy(templateSheet.Name);
                            Worksheet newSheet = workbook.Worksheets[sheetIndex];
                            newSheet.Name = $"Data_{chunkIndex + 1}";
                        }

                        // Bind the current chunk to the designer
                        designer.SetDataSource("Person", chunk);

                        // Process only the current sheet (preserve unrecognized markers = true)
                        designer.Process(sheetIndex, true);

                        // Clear the data source before the next iteration to avoid cross‑contamination
                        designer.ClearDataSource();
                    }
                    catch (Exception exChunk)
                    {
                        Console.WriteLine($"Chunk {chunkIndex + 1} processing error: {exChunk.Message}");
                    }
                }

                // -----------------------------------------------------------------
                // 5. Save the resulting workbook
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "AutoPopulatedMultiSheet.xlsx");
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="count">Number of Person objects to generate.</param>
        /// <returns>List of Person instances.</returns>
        private static List<Person> GeneratePersons(int count)
        {
            var list = new List<Person>(capacity: count);
            for (int i = 1; i <= count; i++)
            {
                // Simple deterministic data – you can replace this with real data source
                list.Add(new Person($"Person_{i}", 20 + (i % 50)));
            }
            return list;
        }
    }
}
