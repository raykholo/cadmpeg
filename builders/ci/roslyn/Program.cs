using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.VisualBasic;

var path = Path.GetFullPath(args[0]);
var solidEdge = path.EndsWith(".ps1", StringComparison.OrdinalIgnoreCase);
var input = File.ReadAllText(path);
var original = input;
if (solidEdge) {
    // PowerShell single-quoted here-string: consume only the embedded VB module.
    var marker = "$source = @'\n";
    var begin = input.IndexOf(marker, StringComparison.Ordinal);
    var end = input.IndexOf("\n'@", begin + marker.Length, StringComparison.Ordinal);
    if (begin < 0 || end < 0) throw new Exception("Missing embedded VB module");
    input = input.Substring(begin + marker.Length, end - begin - marker.Length);
}

var options = new List<string>();
var imports = new List<string> { "Imports System", "Imports Microsoft.VisualBasic", "Imports System.Linq" };
var body = new List<string>();
var inBody = false;
foreach (var line in input.Split('\n')) {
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
var header = options.Concat(imports.Distinct());
// Compile, never execute. Stub the iLogic host and Framework-only serializer,
// active COM lookup and type-library importer APIs absent from .NET 8.
// Keep all builder statements and check VB10 semantics against those signatures.
var source = string.Join("\n", header) + (solidEdge ? "\n" : "\nPublic Class FixtureRule\nPrivate ThisApplication As Object\n") +
    string.Join("\n", body) + (solidEdge ? "\n" : "\nEnd Class\n") + """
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
if (solidEdge) source = source.Replace("System.Runtime.InteropServices.Marshal.GetActiveObject", "FrameworkMarshal.GetActiveObject").Replace("System.Runtime.InteropServices.Marshal.GetTypeLibName", "FrameworkMarshal.GetTypeLibName") + "\n" + """
Public Class FrameworkMarshal
    Public Shared Function GetTypeLibName(library As System.Runtime.InteropServices.ComTypes.ITypeLib) As String
        Throw New NotSupportedException()
    End Function
    Public Shared Function GetActiveObject(progId As String) As Object
        Throw New NotSupportedException()
    End Function
End Class
Namespace System.Runtime.InteropServices
    Public Enum ImporterEventKind
        NOTIF_TYPECONVERTED = 0
        NOTIF_CONVERTWARNING = 1
        ERROR_REFTOINVALIDTYPELIB = 2
    End Enum
    Public Enum TypeLibImporterFlags
        None = 0
    End Enum
    Public Interface ITypeLibImporterNotifySink
        Sub ReportEvent(kind As ImporterEventKind, code As Integer, message As String)
        Function ResolveRef(library As Object) As System.Reflection.Assembly
    End Interface
    Public Class TypeLibConverter
        Public Function ConvertTypeLibToAssembly(library As Object, filename As String, flags As TypeLibImporterFlags, sink As ITypeLibImporterNotifySink, publicKey As Byte(), keyPair As System.Reflection.StrongNameKeyPair, rootNamespace As String, version As Version) As System.Reflection.Emit.AssemblyBuilder
            Throw New NotSupportedException()
        End Function
    End Class
End Namespace
""";
var refs = ((string)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!).Split(Path.PathSeparator)
    .Select(p => MetadataReference.CreateFromFile(p));
var tree = VisualBasicSyntaxTree.ParseText(source, options: new VisualBasicParseOptions(Microsoft.CodeAnalysis.VisualBasic.LanguageVersion.VisualBasic10), path: path + (solidEdge ? " (VB10 Framework host stubs)" : " (iLogic stub wrapper)"));
var compilation = VisualBasicCompilation.Create("FixtureRule", new[] { tree }, refs,
    new VisualBasicCompilationOptions(OutputKind.DynamicallyLinkedLibrary, optionStrict: OptionStrict.Off));
using var output = new MemoryStream();
var result = compilation.Emit(output);
foreach (var d in result.Diagnostics.Where(d => d.Severity == DiagnosticSeverity.Error)) Console.Error.WriteLine(d);
if (!result.Success) return 1;
Console.WriteLine("PASS Roslyn VB.NET compile: " + path);
// A script may also carry a C# here-string ($privacy = @' ... '@) that Windows PowerShell 5.1 compiles with its C# 5 compiler.
var csMarker = "$privacy = @'\n";
var csBegin = original.IndexOf(csMarker, StringComparison.Ordinal);
if (solidEdge && csBegin >= 0) {
    var csEnd = original.IndexOf("\n'@", csBegin + csMarker.Length, StringComparison.Ordinal);
    if (csEnd < 0) throw new Exception("Unterminated embedded C# module");
    var csSource = original.Substring(csBegin + csMarker.Length, csEnd - csBegin - csMarker.Length);
    var csTree = CSharpSyntaxTree.ParseText(csSource, new CSharpParseOptions(Microsoft.CodeAnalysis.CSharp.LanguageVersion.CSharp5), path: path + " (C# 5)");
    var csCompilation = CSharpCompilation.Create("FixtureHelper", new[] { csTree }, refs, new CSharpCompilationOptions(OutputKind.DynamicallyLinkedLibrary));
    using var csOutput = new MemoryStream();
    var csResult = csCompilation.Emit(csOutput);
    foreach (var d in csResult.Diagnostics.Where(d => d.Severity == DiagnosticSeverity.Error)) Console.Error.WriteLine(d);
    if (!csResult.Success) return 1;
    Console.WriteLine("PASS Roslyn C# 5 compile: " + path);
}
return 0;
