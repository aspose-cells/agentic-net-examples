using System;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectByNameDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that will be created/modified.
            // The file will be placed in the same folder as the executable.
            string workbookPath = "OleObjectDemo.xlsx";

            // -----------------------------------------------------------------
            // 1. Create a new workbook and obtain the first worksheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DemoSheet";

            // -----------------------------------------------------------------
            // 2. Prepare dummy data for the OleObject.
            //    - ImageData: a minimal PNG image generated from a base64 string.
            //    - ObjectData: a dummy embedded file (empty byte array is acceptable).
            // -----------------------------------------------------------------
            byte[] imageData = GeneratePlaceholderPng();
            byte[] objectData = new byte[0]; // In a real scenario, load a file: File.ReadAllBytes("document.docx");

            // -----------------------------------------------------------------
            // 3. Add an OleObject to the worksheet.
            // -----------------------------------------------------------------
            OleObject oleObject;
            try
            {
                int oleIndex = sheet.OleObjects.Add(5, 2, 150, 200, imageData);
                oleObject = sheet.OleObjects[oleIndex];
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to add OleObject: {ex.Message}");
                return;
            }

            // Assign a unique name to the OleObject so we can retrieve it later.
            oleObject.Name = "MyEmbeddedOle";
            // Set additional properties to demonstrate modification later.
            oleObject.Label = "Original Label";
            oleObject.DisplayAsIcon = true;
            oleObject.ObjectData = objectData;

            Console.WriteLine($"OleObject added with Name = '{oleObject.Name}'.");

            // -----------------------------------------------------------------
            // 4. Retrieve the OleObject by its Name.
            // -----------------------------------------------------------------
            OleObject retrievedOle = sheet.OleObjects
                                          .FirstOrDefault(o => string.Equals(o.Name, "MyEmbeddedOle", StringComparison.Ordinal));

            if (retrievedOle == null)
            {
                Console.WriteLine("Failed to locate OleObject with the specified name.");
                return;
            }

            Console.WriteLine($"Retrieved OleObject: Name = '{retrievedOle.Name}', Label = '{retrievedOle.Label}'.");

            // -----------------------------------------------------------------
            // 5. Modify the retrieved OleObject.
            // -----------------------------------------------------------------
            retrievedOle.Label = "Modified Label";
            retrievedOle.DisplayAsIcon = false;
            retrievedOle.AutoUpdate = true; // Example of another property change.

            Console.WriteLine("OleObject properties have been updated:");
            Console.WriteLine($"  New Label          : {retrievedOle.Label}");
            Console.WriteLine($"  DisplayAsIcon     : {retrievedOle.DisplayAsIcon}");
            Console.WriteLine($"  AutoUpdate        : {retrievedOle.AutoUpdate}");

            // -----------------------------------------------------------------
            // 6. Save the workbook to persist changes.
            // -----------------------------------------------------------------
            try
            {
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(workbookPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 7. Demonstrate that the saved workbook still contains the modified OleObject.
            // -----------------------------------------------------------------
            try
            {
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine("Saved workbook file not found for verification.");
                    return;
                }

                Workbook loaded = new Workbook(workbookPath);
                Worksheet loadedSheet = loaded.Worksheets["DemoSheet"];
                OleObject loadedOle = loadedSheet.OleObjects
                                                 .FirstOrDefault(o => o.Name == "MyEmbeddedOle");

                if (loadedOle != null)
                {
                    Console.WriteLine("Verification after reload:");
                    Console.WriteLine($"  Name          : {loadedOle.Name}");
                    Console.WriteLine($"  Label         : {loadedOle.Label}");
                    Console.WriteLine($"  DisplayAsIcon : {loadedOle.DisplayAsIcon}");
                    Console.WriteLine($"  AutoUpdate    : {loadedOle.AutoUpdate}");
                }
                else
                {
                    Console.WriteLine("Verification failed: OleObject not found after reload.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during verification load: {ex.Message}");
            }
        }

        /// <summary>
        /// Generates a minimal 1x1 pixel PNG image and returns its byte array.
        /// The PNG data is decoded from a base64 string to avoid System.Drawing dependencies.
        /// </summary>
        private static byte[] GeneratePlaceholderPng()
        {
            const string base64Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK6cAAAAASUVORK5CYII=";
            return Convert.FromBase64String(base64Png);
        }
    }
}