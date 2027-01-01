// Title: Generate a 100,000‑row Excel workbook with Aspose.Cells by processing smart markers in parallel threads (C#)
// Common Searches: c# parallel processing of Aspose.Cells smart markers for large DataTable | using Parallel.ForEach with WorkbookDesigner to split Excel generation into chunks | how to speed up smart marker population in Aspose.Cells with multithreading | best practice for chunked data binding to smart markers in Aspose.Cells | parallel Excel file creation with Aspose.Cells smart markers in .NET
// Tags: parallel smart marker processing Aspose.Cells | WorkbookDesigner multithreaded data binding | chunked DataTable to Excel Aspose.Cells | large dataset Excel generation C# | multithreaded Excel file creation Aspose.Cells

using System;
using System.Data;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;

namespace SmartMarkerParallelProcessing
{
    // The example builds a 100,000‑row Employees DataTable, divides it into five equal chunks, and uses Parallel.ForEach to clone a template workbook, bind each chunk to the 'Employees' smart marker via WorkbookDesigner, process the markers, and save each part as a separate XLSX file, demonstrating multithreaded smart‑marker processing with Aspose.Cells in C#.
    class Program
    {
        // Path to the template workbook that contains smart markers.
        // The template should have a worksheet named "DataSheet" with a smart marker like "&=Employees.Name"
        private const string TemplatePath = "SmartMarkerTemplate.xlsx";

        // Output folder for the generated parts.
        private const string OutputFolder = "Output";

        // Number of rows to generate for the massive data set.
        private const int TotalRows = 100_000;

        // Number of parallel tasks (chunks) to split the data into.
        private const int ParallelChunks = 5;

        static void Main(string[] args)
        {
            try
            {
                // Ensure output directory exists.
                Directory.CreateDirectory(OutputFolder);

                // 1. Build the massive source DataTable.
                DataTable sourceTable = BuildSourceDataTable(TotalRows);

                // 2. Split the source table into chunks.
                int rowsPerChunk = (int)Math.Ceiling((double)TotalRows / ParallelChunks);
                var chunkIndices = new int[ParallelChunks];
                for (int i = 0; i < ParallelChunks; i++) chunkIndices[i] = i;

                // 3. Process each chunk in parallel.
                Parallel.ForEach(chunkIndices, chunkIndex =>
                {
                    try
                    {
                        // Clone the template workbook for this thread.
                        Workbook wb = new Workbook(TemplatePath);

                        // Extract the slice of rows for this chunk.
                        DataTable chunkTable = sourceTable.Clone(); // same schema, no rows
                        int startRow = chunkIndex * rowsPerChunk;
                        int endRow = Math.Min(startRow + rowsPerChunk, TotalRows);

                        for (int r = startRow; r < endRow; r++)
                        {
                            chunkTable.ImportRow(sourceTable.Rows[r]);
                        }

                        // 4. Bind the chunk to the smart marker name used in the template.
                        // Assuming the smart marker uses the data source name "Employees".
                        WorkbookDesigner designer = new WorkbookDesigner(wb);
                        designer.SetDataSource("Employees", chunkTable);

                        // 5. Process smart markers.
                        designer.Process();

                        // 6. (Optional) Refresh dynamic array formulas if they exist.
                        // wb.RefreshDynamicArrayFormulas(true);

                        // 7. Save the processed part.
                        string outPath = Path.Combine(OutputFolder, $"Processed_Part_{chunkIndex + 1}.xlsx");
                        wb.Save(outPath, SaveFormat.Xlsx);
                        Console.WriteLine($"Chunk {chunkIndex + 1} processed and saved to '{outPath}'.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing chunk {chunkIndex + 1}: {ex.Message}");
                    }
                });

                Console.WriteLine("All chunks have been processed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
            }
        }

        private static DataTable BuildSourceDataTable(int rowCount)
        {
            DataTable dt = new DataTable("Employees");
            dt.Columns.Add("Id", typeof(int));
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Department", typeof(string));
            dt.Columns.Add("Salary", typeof(double));

            string[] departments = { "HR", "Finance", "IT", "Marketing", "Sales" };
            Random rnd = new Random();

            for (int i = 1; i <= rowCount; i++)
            {
                DataRow row = dt.NewRow();
                row["Id"] = i;
                row["Name"] = $"Employee_{i}";
                row["Department"] = departments[rnd.Next(departments.Length)];
                row["Salary"] = Math.Round(30000 + rnd.NextDouble() * 70000, 2);
                dt.Rows.Add(row);
            }

            return dt;
        }
    }
}
