using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectClassIdAuditor
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expects a single argument: the full path to the Excel workbook to audit.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            Console.OutputEncoding = Encoding.UTF8;

            if (args.Length != 1)
            {
                Console.WriteLine("Usage: OleObjectClassIdAuditor <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found – \"{workbookPath}\"");
                return;
            }

            try
            {
                // Load the workbook (auto‑detect format)
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook: {Path.GetFileName(workbookPath)}");
                Console.WriteLine($"Worksheets count: {workbook.Worksheets.Count}");

                // Iterate through each worksheet
                for (int wsIndex = 0; wsIndex < workbook.Worksheets.Count; wsIndex++)
                {
                    Worksheet sheet = workbook.Worksheets[wsIndex];
                    OleObjectCollection oleObjects = sheet.OleObjects;

                    if (oleObjects.Count == 0)
                    {
                        continue; // No OLE objects on this sheet
                    }

                    Console.WriteLine($"\nWorksheet \"{sheet.Name}\" contains {oleObjects.Count} OLE object(s):");

                    // Iterate through each OLE object
                    for (int oleIndex = 0; oleIndex < oleObjects.Count; oleIndex++)
                    {
                        OleObject ole = oleObjects[oleIndex];

                        // Retrieve the ClassIdentifier (CLSID) as a byte array
                        byte[] clsIdBytes = ole.ClassIdentifier;

                        // Prepare a readable representation
                        string clsIdHex = clsIdBytes != null && clsIdBytes.Length > 0
                            ? BitConverter.ToString(clsIdBytes).Replace("-", "")
                            : "null";

                        // If the byte array is exactly 16 bytes, format it as a GUID
                        string clsIdGuid = string.Empty;
                        if (clsIdBytes != null && clsIdBytes.Length == 16)
                        {
                            // GUID layout: 4-2-2-2-6 bytes (little‑endian for first three groups)
                            Guid guid = new Guid(clsIdBytes);
                            clsIdGuid = guid.ToString();
                        }

                        Console.WriteLine($"  OLE Object #{oleIndex + 1}");
                        Console.WriteLine($"    ProgID          : {ole.ProgID ?? "null"}");
                        Console.WriteLine($"    Label           : {ole.Label ?? "null"}");
                        Console.WriteLine($"    DisplayAsIcon   : {ole.DisplayAsIcon}");
                        Console.WriteLine($"    ClassIdentifier : {clsIdHex}");
                        if (!string.IsNullOrEmpty(clsIdGuid))
                        {
                            Console.WriteLine($"    ClassIdentifier (GUID) : {clsIdGuid}");
                        }
                    }
                }

                Console.WriteLine("\nAudit completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
                Console.WriteLine("StackTrace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}