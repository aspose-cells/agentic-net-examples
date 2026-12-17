// Title: C# – Load an Excel template via FileStream, bind a DataTable to smart markers with WorkbookDesigner, and obtain the processed workbook as a byte array using Aspose.Cells
// Common Searches: c# aspocells read excel template from filestream and generate byte array | how to set datatable as smart marker source with WorkbookDesigner in Aspose.Cells | saving processed workbook to memory stream as xlsx using Aspose.Cells c# | retrieve byte[] from workbook after processing smart markers Aspose.Cells
// Tags: read template via FileStream Aspose.Cells | bind DataTable to smart markers WorkbookDesigner | process smart markers Aspose.Cells C# | save workbook to MemoryStream as XLSX | extract workbook byte array C#

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsTemplateProcessor
{
    // The example demonstrates loading an Excel template from a FileStream, assigning it to a WorkbookDesigner, binding a DataTable named 'Products' as the smart‑marker data source, processing the markers, saving the result into a MemoryStream as XLSX, and retrieving the final workbook as a byte array.
    class Program
    {
        /// <param name="args">
        /// args[0] – full path to the template file (e.g., "Template.xlsx").
        /// </param>
        static void Main(string[] args)
        {
            // Validate input arguments.
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsTemplateProcessor <templateFilePath>");
                return;
            }

            string templatePath = args[0];

            if (!File.Exists(templatePath))
            {
                Console.WriteLine($"Error: Template file not found at \"{templatePath}\"");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Load the template workbook from a FileStream (any Stream works).
                // ------------------------------------------------------------
                using (FileStream templateStream = new FileStream(templatePath, FileMode.Open, FileAccess.Read))
                {
                    // Create a WorkbookDesigner instance and assign the loaded workbook.
                    WorkbookDesigner designer = new WorkbookDesigner
                    {
                        Workbook = new Workbook(templateStream)
                    };

                    // ------------------------------------------------------------
                    // 2. Prepare a data source that matches the smart markers in the template.
                    //    For this example we assume the template contains markers like:
                    //        &Products.Name
                    //        &Products.Price
                    // ------------------------------------------------------------
                    DataTable productsTable = new DataTable("Products");
                    productsTable.Columns.Add("Name", typeof(string));
                    productsTable.Columns.Add("Price", typeof(double));

                    // Sample data rows.
                    productsTable.Rows.Add("Apple", 1.25);
                    productsTable.Rows.Add("Banana", 0.80);
                    productsTable.Rows.Add("Cherry", 2.10);

                    // Bind the DataTable to the designer. The table name ("Products") must match
                    // the marker prefix used in the template.
                    designer.SetDataSource(productsTable);

                    // ------------------------------------------------------------
                    // 3. Process the smart markers – this populates the worksheet cells.
                    // ------------------------------------------------------------
                    designer.Process();

                    // ------------------------------------------------------------
                    // 4. Save the processed workbook into a MemoryStream and obtain the byte array.
                    // ------------------------------------------------------------
                    using (MemoryStream outputStream = new MemoryStream())
                    {
                        // Save in the desired format (XLSX is used here).
                        designer.Workbook.Save(outputStream, SaveFormat.Xlsx);

                        // Ensure all data is flushed to the stream.
                        outputStream.Flush();

                        // Retrieve the raw bytes.
                        byte[] resultBytes = outputStream.ToArray();

                        // Output some diagnostic information.
                        Console.WriteLine($"Successfully generated workbook. Byte array length: {resultBytes.Length}");

                        // (Optional) Write the byte array to a file for manual verification.
                        // string outPath = Path.Combine(Path.GetDirectoryName(templatePath) ?? "", "Result.xlsx");
                        // File.WriteAllBytes(outPath, resultBytes);
                        // Console.WriteLine($"Result written to: {outPath}");
                    }
                }
            }
            catch (Exception ex)
            {
                // Any exception is reported to the console – no failures are hidden.
                Console.WriteLine("An error occurred while processing the template:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
