using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace UpdateOleLabelDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths used in the demo – adjust as needed.
            string workbookPath = "LinkedOleDemo.xlsx";
            string linkedFilePath = "SampleDocument.docx";

            // Ensure the linked file exists; create a simple placeholder if it does not.
            try
            {
                if (!File.Exists(linkedFilePath))
                {
                    File.WriteAllText(linkedFilePath, "This is a placeholder document for the linked OLE object.");
                    Console.WriteLine($"Created placeholder linked file: {linkedFilePath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create placeholder file: {ex.Message}");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // ---------------------------------------------------------------
                // 2. Add a linked OLE object to the worksheet.
                //    Use an empty byte array for the embedded data, then mark it as linked.
                // ---------------------------------------------------------------
                int oleIndex = sheet.OleObjects.Add(5, 5, 120, 200, new byte[0]);
                OleObject oleObject = sheet.OleObjects[oleIndex];

                // Mark the object as a linked OLE and set the source file path.
                oleObject.IsLink = true;
                oleObject.ObjectSourceFullName = linkedFilePath;

                // ---------------------------------------------------------------
                // 3. Update the display label of the linked OLE object.
                // ---------------------------------------------------------------
                string newLabel = "Project Specification – v1.2";
                oleObject.Label = newLabel;
                Console.WriteLine($"Set OLE object label to: \"{newLabel}\"");

                // ---------------------------------------------------------------
                // 4. Save the workbook.
                // ---------------------------------------------------------------
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {workbookPath}");

                // ---------------------------------------------------------------
                // 5. Reload the workbook to verify that the label was persisted.
                // ---------------------------------------------------------------
                Workbook reloaded = new Workbook(workbookPath);
                OleObject reloadedOle = reloaded.Worksheets[0].OleObjects[0];
                Console.WriteLine($"Reloaded OLE object label: \"{reloadedOle.Label}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while updating the OLE object label:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}