using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectGuidDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for temporary files and final workbook
            string tempFolder = Path.Combine(Path.GetTempPath(), "OleObjectGuidDemo");
            Directory.CreateDirectory(tempFolder);

            string sampleTextPath = Path.Combine(tempFolder, "sample.txt");
            string outputWorkbookPath = Path.Combine(tempFolder, "OleObjectWithNewGuid.xlsx");

            try
            {
                // ------------------------------------------------------------
                // 1. Create a simple text file that will be embedded as OLE data
                // ------------------------------------------------------------
                File.WriteAllText(sampleTextPath, "This is a sample text file embedded as an OLE object.");

                // Read the file bytes (this will become the embedded object data)
                byte[] objectData = File.ReadAllBytes(sampleTextPath);

                // ------------------------------------------------------------
                // 2. Create a new workbook and get the first worksheet
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 3. Add an OLE object placeholder.
                //    The Add method requires image data for the icon; we can supply an empty array.
                // ------------------------------------------------------------
                int oleIndex = sheet.OleObjects.Add(5, 2, 150, 150, new byte[0]);
                OleObject oleObject = sheet.OleObjects[oleIndex];

                // ------------------------------------------------------------
                // 4. Embed the text file data into the OLE object
                // ------------------------------------------------------------
                oleObject.ObjectData = objectData;

                // ------------------------------------------------------------
                // 5. Generate a new GUID and assign it to the ClassIdentifier property.
                //    ClassIdentifier expects a 16‑byte array representing the GUID.
                // ------------------------------------------------------------
                Guid newGuid = Guid.NewGuid();
                byte[] guidBytes = newGuid.ToByteArray(); // 16‑byte representation
                oleObject.ClassIdentifier = guidBytes;

                // Optional: set additional properties for clarity
                oleObject.DisplayAsIcon = true;               // Show as an icon
                oleObject.Label = "Embedded Text File";       // Tooltip/label
                oleObject.ProgID = "Word.Document.12";        // Example ProgID (change as needed)

                // ------------------------------------------------------------
                // 6. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);

                // ------------------------------------------------------------
                // 7. Output information to the console
                // ------------------------------------------------------------
                Console.WriteLine("Workbook saved to: " + outputWorkbookPath);
                Console.WriteLine("New GUID assigned to OleObject.ClassIdentifier: " + newGuid);
                Console.WriteLine("ClassIdentifier byte length: " + oleObject.ClassIdentifier.Length);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up temporary text file (optional)
                if (File.Exists(sampleTextPath))
                {
                    try { File.Delete(sampleTextPath); } catch { /* ignore */ }
                }
            }
        }
    }
}