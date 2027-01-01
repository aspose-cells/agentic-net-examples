using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectExtractor
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: OleObjectExtractor <input‑excel‑file>");
                return;
            }

            string inputPath = args[0];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found – \"{inputPath}\"");
                return;
            }

            Workbook workbook = null;
            try
            {
                // Load the workbook
                workbook = new Workbook(inputPath);
                // Target cell J7 -> zero‑based indices: row 6, column 9
                const int targetRow = 6;
                const int targetColumn = 9;

                // Find the OLE object that starts at the target cell
                OleObject targetOle = null;
                foreach (OleObject ole in workbook.Worksheets[0].OleObjects)
                {
                    if (ole.UpperLeftRow == targetRow && ole.UpperLeftColumn == targetColumn)
                    {
                        targetOle = ole;
                        break;
                    }
                }

                if (targetOle == null)
                {
                    Console.WriteLine("No embedded OLE object found at cell J7.");
                    return;
                }

                // Retrieve the embedded data (byte array)
                byte[] oleData = targetOle.ObjectData;
                if (oleData == null || oleData.Length == 0)
                {
                    Console.WriteLine("The OLE object at J7 does not contain any data.");
                    return;
                }

                // Write the data to a temporary file
                string tempFilePath = Path.Combine(Path.GetTempPath(), $"OleObject_J7_{Guid.NewGuid():N}.bin");
                File.WriteAllBytes(tempFilePath, oleData);
                Console.WriteLine($"OLE object extracted successfully to: {tempFilePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Ensure the workbook is properly disposed
                if (workbook != null)
                {
                    workbook.Dispose();
                }
            }
        }
    }
}