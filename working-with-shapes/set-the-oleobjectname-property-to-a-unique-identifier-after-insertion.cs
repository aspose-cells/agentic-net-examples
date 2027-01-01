using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectNameDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output workbook
            string outputPath = "OleObjectWithUniqueName.xlsx";

            // Temporary file that will be embedded as an OLE object
            string tempFilePath = Path.Combine(Path.GetTempPath(), "SampleEmbedded.txt");

            try
            {
                // ------------------------------------------------------------
                // 1. Prepare a simple text file to embed
                // ------------------------------------------------------------
                File.WriteAllText(tempFilePath, "This is a sample embedded file for OleObject demo.");

                // Read the file bytes – this will be the native data of the OLE object
                byte[] objectData = File.ReadAllBytes(tempFilePath);

                // ------------------------------------------------------------
                // 2. Create a new workbook and get the first worksheet
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 3. Insert the OLE object into the worksheet
                //    Parameters: upper left row, upper left column, width (pixels), height (pixels), object data
                // ------------------------------------------------------------
                int oleIndex = sheet.OleObjects.Add(5, 2, 150, 100, objectData);
                OleObject oleObject = sheet.OleObjects[oleIndex];

                // ------------------------------------------------------------
                // 4. Assign a unique identifier to the OleObject.Name property
                //    Using a GUID guarantees uniqueness across workbooks
                // ------------------------------------------------------------
                string uniqueName = "OleObj_" + Guid.NewGuid().ToString("N");
                oleObject.Name = uniqueName;

                // Optional: set a few additional properties for clarity
                oleObject.DisplayAsIcon = true;               // Show as an icon
                oleObject.Label = "Embedded Text File";       // Tooltip/label
                oleObject.ProgID = "Word.Document.12";        // Program ID for a text file (generic)
                oleObject.IsLink = false;                     // Embed the data, not a link
                oleObject.IsAutoSize = true;                  // Auto‑size the icon

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'.");

                // ------------------------------------------------------------
                // 6. Verify that the Name property was set correctly
                // ------------------------------------------------------------
                Console.WriteLine($"Inserted OleObject Name: {oleObject.Name}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Clean up the temporary file if it still exists
                if (File.Exists(tempFilePath))
                {
                    try
                    {
                        File.Delete(tempFilePath);
                    }
                    catch
                    {
                        // Suppress any cleanup errors – not critical for the demo
                    }
                }
            }
        }
    }
}