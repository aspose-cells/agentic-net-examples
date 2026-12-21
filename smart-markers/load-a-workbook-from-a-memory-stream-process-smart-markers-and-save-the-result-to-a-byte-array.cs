// Title: Load an Excel workbook from a MemoryStream, process smart markers with Aspose.Cells WorkbookDesigner, and obtain the result as a byte array in C#
// Common Searches: c# load excel file from byte array using Aspose.Cells and process smart markers | how to use WorkbookDesigner to process smart markers and get output as byte array | Aspose.Cells example for processing smart markers from a memory stream | save processed smart marker workbook to byte[] in .NET | binding DataSet to smart markers in Aspose.Cells C# tutorial
// Tags: load workbook from memory stream Aspose.Cells | process smart markers with WorkbookDesigner | save workbook to byte array C# | bind DataSet to smart markers Aspose.Cells | in‑memory Excel template smart markers | Aspose.Cells smart marker processing example

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSmartMarkerDemo
{
    // Demonstrates creating an in‑memory Excel template containing smart markers, loading it from a MemoryStream, binding a DataSet with product data to a WorkbookDesigner, processing the smart markers, and saving the resulting workbook to a byte array using Aspose.Cells in C#.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // Step 1: Create a simple template workbook that contains smart markers.
                // ------------------------------------------------------------
                Workbook templateWorkbook = new Workbook();
                Worksheet templateSheet = templateWorkbook.Worksheets[0];

                // Header row
                templateSheet.Cells["A1"].PutValue("Product");
                templateSheet.Cells["B1"].PutValue("Quantity");

                // Smart marker rows (note the smart marker syntax)
                templateSheet.Cells["A2"].PutValue("&=Products.ProductName");
                templateSheet.Cells["B2"].PutValue("&=Products.Quantity");

                // Save the template to a memory stream (simulating an external source)
                byte[] templateBytes;
                using (MemoryStream tmplStream = new MemoryStream())
                {
                    templateWorkbook.Save(tmplStream, SaveFormat.Xlsx);
                    templateBytes = tmplStream.ToArray();
                }

                // ------------------------------------------------------------
                // Step 2: Load the workbook from the memory stream.
                // ------------------------------------------------------------
                WorkbookDesigner designer;
                using (MemoryStream inputStream = new MemoryStream(templateBytes))
                {
                    // The Workbook constructor that accepts a Stream is used here.
                    Workbook loadedWorkbook = new Workbook(inputStream);
                    designer = new WorkbookDesigner
                    {
                        Workbook = loadedWorkbook
                    };
                }

                // ------------------------------------------------------------
                // Step 3: Prepare a data source for the smart markers.
                // ------------------------------------------------------------
                DataSet dataSet = new DataSet();
                DataTable productsTable = new DataTable("Products");
                productsTable.Columns.Add("ProductName", typeof(string));
                productsTable.Columns.Add("Quantity", typeof(int));

                // Sample data rows
                productsTable.Rows.Add("Apple", 120);
                productsTable.Rows.Add("Banana", 85);
                productsTable.Rows.Add("Cherry", 57);

                dataSet.Tables.Add(productsTable);

                // Bind the data source to the designer
                designer.SetDataSource(dataSet);

                // ------------------------------------------------------------
                // Step 4: Process the smart markers.
                // ------------------------------------------------------------
                // The boolean parameter indicates whether to clear existing data before processing.
                designer.Process(true);

                // ------------------------------------------------------------
                // Step 5: Save the processed workbook to a byte array.
                // ------------------------------------------------------------
                byte[] resultBytes;
                using (MemoryStream outputStream = new MemoryStream())
                {
                    designer.Workbook.Save(outputStream, SaveFormat.Xlsx);
                    resultBytes = outputStream.ToArray();
                }

                // ------------------------------------------------------------
                // Step 6: Verify the result (optional - write to console and file).
                // ------------------------------------------------------------
                Console.WriteLine("Smart marker processing completed successfully.");
                Console.WriteLine($"Resulting workbook size: {resultBytes.Length} bytes.");

                // For demonstration purposes, write the result to a file in the current directory.
                // This line can be removed if only the byte array is needed.
                File.WriteAllBytes("ProcessedSmartMarkers.xlsx", resultBytes);
                Console.WriteLine("Processed workbook saved as 'ProcessedSmartMarkers.xlsx'.");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output full exception details.
                Console.Error.WriteLine("An error occurred during smart marker processing:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
