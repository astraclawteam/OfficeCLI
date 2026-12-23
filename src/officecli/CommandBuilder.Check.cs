// Copyright 2026 OfficeCLI (https://OfficeCLI.AI)
// SPDX-License-Identifier: Apache-2.0

using System.CommandLine;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml.Linq;
using OfficeCli.Core;
using OfficeCli.Handlers;

namespace OfficeCli;

static partial class CommandBuilder
{
    internal static List<ValidationError> FilterBaselineValidationErrors(
        List<ValidationError> errors, string filePath, string baselinePath)
    {
        using var source = DocumentHandlerFactory.Open(baselinePath);
        var sourceErrors = source.Validate();
        using var oldZip = new ZipArchive(new FileStream(baselinePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite), ZipArchiveMode.Read);
        using var newZip = new ZipArchive(new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite), ZipArchiveMode.Read);
        string ThemeSignature(ZipArchive zip) {
            var rels=zip.GetEntry("ppt/_rels/presentation.xml.rels");
            if(rels==null) return "";
            using var stream=rels.Open();
            var themes=XDocument.Load(stream).Root!.Elements().Where(e => (string?)e.Attribute("Type") == "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme");
            var values=new List<string>();
            foreach(var theme in themes) {
                if((string?)theme.Attribute("TargetMode")=="External") return "";
                var target=new Uri(new Uri("http://package/ppt/"),(string?)theme.Attribute("Target") ?? "").AbsolutePath.TrimStart('/');
                var entry=zip.GetEntry(target); if(entry==null) return "";
                using var bytes=entry.Open();
                values.Add(string.Join("|", theme.Attributes().Where(a => !a.IsNamespaceDeclaration).OrderBy(a => a.Name.ToString()).Select(a => a.Name + "=" + a.Value)) + Convert.ToHexString(SHA256.HashData(bytes)));
            }
            return string.Join("\n",values.Order());
        }
        var oldThemes=ThemeSignature(oldZip);
        var sameThemes=oldThemes.Length>0 && oldThemes==ThemeSignature(newZip);
        // True multiset diff by (ErrorType, Description, Part) so pre-existing vendor
        // schema quirks (e.g. WPS etCustomData, legacy styles.xml / slide XML) in a
        // modified part do not block legitimate edits, while any genuinely new error
        // (or increased error count) is still surfaced.
        var remainingExact = sourceErrors
            .GroupBy(e => (e.ErrorType, e.Description, e.Path, e.Part))
            .ToDictionary(g => g.Key, g => g.Count());
        var remainingByPart = sourceErrors
            .Where(e => e.ErrorType == "Schema" && e.Part != null)
            .GroupBy(e => (e.ErrorType, e.Description, e.Part))
            .ToDictionary(g => g.Key, g => g.Count());
        return errors.Where(e => {
            var exactKey = (e.ErrorType, e.Description, e.Path, e.Part);
            var inheritedTheme = sameThemes && e.ErrorType == "Package" && e.Part == "/ppt/presentation.xml" && e.Description.Contains("can only have one instance of relationship") && e.Description.Contains("relationships/theme");
            if (inheritedTheme && remainingExact.TryGetValue(exactKey, out var tCount) && tCount > 0)
            {
                remainingExact[exactKey] = tCount - 1;
                return false;
            }
            if (e.ErrorType == "Schema" && e.Part != null)
            {
                if (remainingExact.TryGetValue(exactKey, out var exactCount) && exactCount > 0)
                {
                    remainingExact[exactKey] = exactCount - 1;
                    var partKey = (e.ErrorType, e.Description, e.Part);
                    if (remainingByPart.TryGetValue(partKey, out var pCount) && pCount > 0)
                        remainingByPart[partKey] = pCount - 1;
                    return false;
                }
                var looseKey = (e.ErrorType, e.Description, e.Part);
                if (remainingByPart.TryGetValue(looseKey, out var looseCount) && looseCount > 0)
                {
                    remainingByPart[looseKey] = looseCount - 1;
                    return false;
                }
            }
            return true;
        }).ToList();
    }

    private static Command BuildValidateCommand(Option<bool> jsonOption)
    {
        var validateFileArg = new Argument<FileInfo>("file") { Description = "Office document path (required even with open/close mode)" };
        var validateCommand = new Command("validate", "Validate document against OpenXML schema");
        var baselineOption = new Option<FileInfo?>("--baseline") { Description = "Report only new validation errors compared with this preserved source file" };
        validateCommand.Add(baselineOption);
        validateCommand.Add(validateFileArg);
        validateCommand.Add(jsonOption);
        validateCommand.SetAction(result => { var json = result.GetValue(jsonOption); return SafeRun(() =>
        {
            var file = result.GetValue(validateFileArg)!;

#if !CLOUD_ONLY
            if (result.GetValue(baselineOption) == null && TryResident(file.FullName, req =>
            {
                req.Command = "validate";
                req.Json = json;
            }, json) is {} rc) return rc;
#endif

            using var handler = DocumentHandlerFactory.Open(file.FullName);
            var errors = handler.Validate();
            if (result.GetValue(baselineOption) is {} baseline)
            {
                errors = FilterBaselineValidationErrors(errors, file.FullName, baseline.FullName);
            }
            if (json)
            {
                var validationJson = FormatValidationErrors(errors);
                // JSON Envelope contract: validate is a *judgment* command —
                // schema errors mean the document failed validation, so the
                // envelope must reflect that on success. exit code already
                // mirrors this at line below.
                Console.WriteLine(OutputFormatter.WrapEnvelope(validationJson, success: errors.Count == 0));
            }
            else
            {
                if (errors.Count == 0)
                {
                    Console.WriteLine("Validation passed: no errors found.");
                }
                else
                {
                    // R7-bt-4: schema validation reports go to stderr —
                    // callers piping `validate` for CI gates need to see
                    // the failure summary on the diagnostic stream rather
                    // than mixed into stdout. Mirrors the resident path.
                    Console.Error.WriteLine($"Found {errors.Count} validation error(s):");
                    foreach (var err in errors)
                    {
                        Console.Error.WriteLine($"  [{err.ErrorType}] {err.Description}");
                        if (err.Path != null) Console.Error.WriteLine($"    Path: {err.Path}");
                        if (err.Part != null) Console.Error.WriteLine($"    Part: {err.Part}");
                    }
                }
            }
            return errors.Count > 0 ? 1 : 0;
        }, json); });

        return validateCommand;
    }
}
