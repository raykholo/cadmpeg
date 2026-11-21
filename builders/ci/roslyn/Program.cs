using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.VisualBasic;

var path = Path.GetFullPath(args[0]);
var options = new List<string>();
var imports = new List<string> { "Imports System", "Imports Microsoft.VisualBasic", "Imports System.Linq" };
var body = new List<string>();
var inBody = false;
foreach (var line in File.ReadAllLines(path)) {
    if (!inBody && line.StartsWith("AddReference ")) {
        if (!new[] { "AddReference \"System.Web.Extensions.dll\"", "AddReference \"System.IO.Compression.FileSystem.dll\"", "AddReference \"System.IO.Compression.dll\"" }.Contains(line))
            throw new Exception("Unsupported iLogic reference: " + line);
        continue;
    }
    if (!inBody && line.StartsWith("Option ")) options.Add(line);
    else if (!inBody && line.StartsWith("Imports ")) imports.Add(line);
    else {
        if (line.Trim().Length != 0 && !line.TrimStart().StartsWith("'")) inBody = true;
        body.Add(line);
    }
}
var header = options.Concat(imports);
// Compile, never execute. Only the iLogic host and unavailable .NET Framework
// JSON serializer are stubbed; all standard VB/.NET semantics are checked.
var source = string.Join("\n", header) + "\nPublic Class FixtureRule\nPrivate ThisApplication As Object\n" +
    string.Join("\n", body) + "\nEnd Class\n" + """
Namespace System.Web.Script.Serialization
    Public Class JavaScriptSerializer
        Public Property MaxJsonLength As Integer
        Public Function Serialize(value As Object) As String
            Throw New NotSupportedException()
        End Function
        Public Function DeserializeObject(value As String) As Object
            Throw New NotSupportedException()
        End Function
    End Class
End Namespace
""";
var refs = ((string)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!).Split(Path.PathSeparator)
    .Select(p => MetadataReference.CreateFromFile(p));
var tree = VisualBasicSyntaxTree.ParseText(source, path: path + " (iLogic stub wrapper)");
var compilation = VisualBasicCompilation.Create("FixtureRule", new[] { tree }, refs,
    new VisualBasicCompilationOptions(OutputKind.DynamicallyLinkedLibrary, optionStrict: OptionStrict.Off));
using var output = new MemoryStream();
var result = compilation.Emit(output);
foreach (var d in result.Diagnostics.Where(d => d.Severity == DiagnosticSeverity.Error)) Console.Error.WriteLine(d);
if (!result.Success) return 1;
Console.WriteLine("PASS Roslyn VB.NET compile: " + path);
return 0;
