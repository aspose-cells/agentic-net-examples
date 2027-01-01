using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectEditor
{
    class Program
    {
        /// <summary>
        /// Entry point.
        /// Expected arguments:
        ///   1. Path to the source Excel workbook that contains the OLE object.
        ///   2. Path to the new Word document that will become the OLE object's source.
        ///   3. Path where the modified workbook will be saved.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: OleObjectEditor <inputWorkbook.xlsx> <newWordDoc.docx> <outputWorkbook.xlsx>");
                return;
            }

            string inputWorkbookPath = args[0];
            string newWordDocPath = args[1];
            string outputWorkbookPath = args[2];

            // Validate input files
            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: Input workbook not found at \"{inputWorkbookPath}\"");
                return;
            }

            if (!File.Exists(newWordDocPath))
            {
                Console.WriteLine($"Error: New Word document not found at \"{newWordDocPath}\"");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputWorkbookPath);

                // For demonstration we work with the first worksheet.
                // Adjust as needed (e.g., locate by name).
                Worksheet worksheet = workbook.Worksheets[0];

                // Access the collection of OLE objects on the worksheet
                OleObjectCollection oleObjects = worksheet.OleObjects;

                if (oleObjects.Count == 0)
                {
                    Console.WriteLine("No OLE objects found in the first worksheet.");
                    return;
                }

                // Edit the first OLE object (or iterate to find a specific one)
                OleObject ole = oleObjects[0];

                // Update the source file path to the new Word document.
                // Setting IsLink = true makes the OLE object a linked object.
                ole.IsLink = true;
                ole.ObjectSourceFullName = newWordDocPath;

                // Update additional properties to reflect the new source
                ole.FileFormatType = FileFormatType.Docx;          // Word document format
                ole.Label = Path.GetFileNameWithoutExtension(newWordDocPath);
                ole.DisplayAsIcon = true;                         // Show as an icon
                ole.AutoUpdate = true;                            // Auto‑update when the source changes
                ole.ProgID = "Word.Document.12";                  // ProgID for modern Word
                ole.AlternativeText = $"Linked Word document: {ole.Label}";
                ole.Title = ole.Label;

                // Optionally embed the Word document data instead of linking.
                // Uncomment the following lines if you prefer an embedded object.
                /*
                byte[] wordData = File.ReadAllBytes(newWordDocPath);
                ole.IsLink = false;
                ole.ObjectData = wordData;
                ole.ObjectSourceFullName = newWordDocPath; // still useful for reference
                */

                // Save the modified workbook
                workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully updated OLE object and saved workbook to \"{outputWorkbookPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}