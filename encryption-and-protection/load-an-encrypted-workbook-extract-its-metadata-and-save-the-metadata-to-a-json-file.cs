// Title: Read a password‑protected Excel workbook and export its built‑in and custom document properties to a JSON file with Aspose.Cells for .NET
// Common Searches: C# load password protected .xlsx using Aspose.Cells LoadOptions and retrieve metadata | how to extract built‑in and custom document properties from an encrypted Excel file in .NET | save Excel workbook metadata to JSON with Aspose.Cells and System.Text.Json | Aspose.Cells example for reading encrypted workbook properties and writing to JSON file | C# code to open encrypted workbook with password and export its properties to JSON
// Tags: Aspose.Cells LoadOptions password protected workbook | WorkbookMetadata extract document properties | serialize Excel metadata to JSON with System.Text.Json | C# export built‑in and custom properties from .xlsx | encrypted workbook metadata extraction Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;
using Aspose.Cells.Metadata;

namespace AsposeCellsMetadataExport
{
    // The sample verifies the encrypted Excel file exists, loads it using LoadOptions with the supplied password, creates a MetadataOptions object for document properties, and uses WorkbookMetadata to collect both built‑in and custom properties. It then builds a DTO, serializes it to indented JSON via System.Text.Json, and writes the output to a specified file, with comprehensive error handling throughout.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Adjust these paths and password according to your environment.
            // -----------------------------------------------------------------
            string encryptedWorkbookPath = "EncryptedWorkbook.xlsx";   // Path to the encrypted workbook
            string workbookPassword = "myPassword";                  // Password for the encrypted workbook
            string outputJsonPath = "WorkbookMetadata.json";         // Path where JSON will be saved

            try
            {
                // -------------------------------------------------------------
                // Verify that the encrypted workbook file exists.
                // -------------------------------------------------------------
                if (!File.Exists(encryptedWorkbookPath))
                {
                    Console.Error.WriteLine($"Error: File '{encryptedWorkbookPath}' not found.");
                    return;
                }

                // -------------------------------------------------------------
                // 1. Load the encrypted workbook using LoadOptions with password.
                // -------------------------------------------------------------
                var loadOptions = new LoadOptions(LoadFormat.Xlsx) { Password = workbookPassword };

                Console.WriteLine("Loading encrypted workbook...");
                var workbook = new Workbook(encryptedWorkbookPath, loadOptions);
                Console.WriteLine("Workbook loaded successfully.");

                // -------------------------------------------------------------
                // 2. Create MetadataOptions to request document properties.
                // -------------------------------------------------------------
                var metaOptions = new MetadataOptions(MetadataType.DocumentProperties);

                // -------------------------------------------------------------
                // 3. Initialise WorkbookMetadata using the same file and options.
                // -------------------------------------------------------------
                var metadata = new WorkbookMetadata(encryptedWorkbookPath, metaOptions);

                // -------------------------------------------------------------
                // 4. Gather metadata into a serializable structure.
                // -------------------------------------------------------------
                var metaDto = new
                {
                    BuiltIn = new Dictionary<string, object>(),
                    Custom = new Dictionary<string, object>()
                };

                // Built‑in properties
                foreach (var prop in metadata.BuiltInDocumentProperties)
                {
                    metaDto.BuiltIn.Add(prop.Name, prop.Value);
                }

                // Custom properties
                foreach (var customProp in metadata.CustomDocumentProperties)
                {
                    metaDto.Custom.Add(customProp.Name, customProp.Value);
                }

                // -------------------------------------------------------------
                // 5. Serialize the DTO to JSON using System.Text.Json.
                // -------------------------------------------------------------
                string jsonString;
                try
                {
                    jsonString = JsonSerializer.Serialize(metaDto, new JsonSerializerOptions { WriteIndented = true });
                }
                catch (Exception jsonEx)
                {
                    Console.Error.WriteLine("Failed to serialize metadata to JSON:");
                    Console.Error.WriteLine(jsonEx.Message);
                    return;
                }

                // -------------------------------------------------------------
                // 6. Write JSON to the output file.
                // -------------------------------------------------------------
                File.WriteAllText(outputJsonPath, jsonString);
                Console.WriteLine($"Metadata successfully saved to '{outputJsonPath}'.");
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
