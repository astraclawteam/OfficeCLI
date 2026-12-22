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
                using var source = DocumentHandlerFactory.Open(baseline.FullName);
                using var oldZip = new ZipArchive(new FileStream(baseline.FullName, FileMode.Open, FileAccess.Read, FileShare.ReadWrite), ZipArchiveMode.Read);
                using var newZip = new ZipArchive(new FileStream(file.FullName, FileMode.Open, FileAccess.Read, FileShare.ReadWrite), ZipArchiveMode.Read);
                var unchanged = new HashSet<string>();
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
                foreach (var part in errors.Select(e => e.Part).OfType<string>().Distinct())
                {
                    var a = oldZip.GetEntry(part.TrimStart('/')); var b = newZip.GetEntry(part.TrimStart('/'));
                    if (a == null || b == null || a.Length != b.Length) continue;
                    using var aa = a.Open(); using var bb = b.Open();
                    if (SHA256.HashData(aa).SequenceEqual(SHA256.HashData(bb))) unchanged.Add(part);
                }
                var remaining = source.Validate().GroupBy(e => (e.ErrorType, e.Description, e.Path, e.Part)).ToDictionary(g => g.Key, g => g.Count());
                errors = errors.Where(e => {
                    var key = (e.ErrorType, e.Description, e.Path, e.Part);
                    // Retain a vendor duplicate-theme relationship only when its exact graph and theme bytes are unchanged.
                    var inheritedTheme = sameThemes && e.ErrorType == "Package" && e.Part == "/ppt/presentation.xml" && e.Description.Contains("can only have one instance of relationship") && e.Description.Contains("relationships/theme");
                    if (!(inheritedTheme || (e.ErrorType == "Schema" && e.Part != null && unchanged.Contains(e.Part))) || !remaining.TryGetValue(key, out var count) || count == 0) return true;
                    remaining[key] = count - 1; return false;
                }).ToList();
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
