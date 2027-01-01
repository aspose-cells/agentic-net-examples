// Title: Hide background OLE objects in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells hide OLE objects whose names start with bg_ | Set OleObject IsHidden to true in an Excel file using Aspose.Cells | How to make embedded OLE objects invisible in a generated workbook with Aspose.Cells .NET | Hide background OLE objects programmatically in Excel using Aspose.Cells C#
// Tags: Aspose.Cells programmatic OleObject hiding | C# set OleObject IsHidden | Excel background OLE object visibility | name prefix filtering for OLE objects Aspose.Cells | programmatically hide embedded OLE objects

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectVisibilityDemo
{
    // The example loads or creates an Excel workbook, adds sample OLE objects, then iterates through each worksheet to find OLE objects whose names begin with "bg_" and hides them by setting the IsHidden property to true, finally saving the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                // Load an existing workbook if it exists; otherwise create a new one with sample data.
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample OLE objects.");
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];

                    // Create a dummy byte array to act as image data for the OLE object icon.
                    // In a real scenario you would use actual image bytes.
                    byte[] dummyImage = new byte[0];

                    // Add a foreground OLE object (will stay visible).
                    int foreIndex = sheet.OleObjects.Add(2, 2, 150, 150, dummyImage);
                    OleObject foreOle = sheet.OleObjects[foreIndex];
                    foreOle.Name = "fg_Report";
                    foreOle.Label = "Foreground Report";

                    // Add a background OLE object (should be hidden).
                    int backIndex = sheet.OleObjects.Add(5, 5, 150, 150, dummyImage);
                    OleObject backOle = sheet.OleObjects[backIndex];
                    backOle.Name = "bg_Logo";
                    backOle.Label = "Background Logo";

                    // Save the temporary workbook so we have a file to work with later.
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }

                // Process each worksheet.
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    Console.WriteLine($"Processing worksheet \"{ws.Name}\"...");

                    // Iterate through all OleObjects in the current worksheet.
                    for (int i = 0; i < ws.OleObjects.Count; i++)
                    {
                        OleObject ole = ws.OleObjects[i];

                        // Determine if this object is a background object.
                        // The demo uses a naming convention: names that start with "bg_".
                        bool isBackground = ole.Name != null && ole.Name.StartsWith("bg_", StringComparison.OrdinalIgnoreCase);

                        if (isBackground)
                        {
                            // Hide the object by setting IsHidden to true.
                            ole.IsHidden = true;
                            Console.WriteLine($"OleObject \"{ole.Name}\" (index {i}) hidden via IsHidden property.");
                        }
                        else
                        {
                            Console.WriteLine($"OleObject \"{ole.Name}\" (index {i}) left unchanged.");
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with updated OleObject visibility to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
