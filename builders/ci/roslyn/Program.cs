using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.VisualBasic;

// "--smoke <rule.vb>": run the iLogic rule's Main() on .NET 8 against stub objects with every FIXTURE_* variable unset.
// "--ilogic2025 <rule.vb>": compile the rule the way Inventor 2025's iLogic wraps it (on .NET 8): the rule's class starts at
// Sub Main, so anything above Sub Main stays at namespace level, and the Inventor namespace is imported, whose Path, File,
// FileOptions and Environment hide System's (a volunteer's 2025 log, 12-06: 370 errors from exactly these).
var smoke = args[0] == "--smoke";
var ilogic2025 = args[0] == "--ilogic2025";
var net8 = smoke || ilogic2025;
var path = Path.GetFullPath(args[smoke || ilogic2025 ? 1 : 0]);
// The Solid Edge program source (FixtureBuilder-SolidEdge.vb) is the console script's VB module plus a program entry: the same
// Framework stubs, no here-string to cut out, and Windows Forms dialog stubs (the .NET 8 SDK has no Windows Forms).
var program = path.EndsWith("FixtureBuilder-SolidEdge.vb", StringComparison.OrdinalIgnoreCase);
var solidEdge = program || path.EndsWith(".ps1", StringComparison.OrdinalIgnoreCase);
var input = File.ReadAllText(path);
var original = input;
if (solidEdge && !program) {
    // PowerShell single-quoted here-string: consume only the embedded VB module.
    var marker = "$source = @'\n";
    var begin = input.IndexOf(marker, StringComparison.Ordinal);
    var end = input.IndexOf("\n'@", begin + marker.Length, StringComparison.Ordinal);
    if (begin < 0 || end < 0) throw new Exception("Missing embedded VB module");
    input = input.Substring(begin + marker.Length, end - begin - marker.Length);
}

var options = new List<string>();
// iLogic rules: Inventor 2016's default imports only (no System.Linq: a rule that calls LINQ must import it itself, as on
// Inventor 2016). The Solid Edge sources keep their earlier imports.
var imports = solidEdge
    ? new List<string> { "Imports System", "Imports Microsoft.VisualBasic", "Imports System.Linq" }
    : new List<string> { "Imports System", "Imports System.Math", "Imports System.Collections", "Imports Microsoft.VisualBasic" };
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
// The smoke run only executes; the 4.5 compile above already refuses a LINQ call without its import, so the smoke wrapper may import it.
if (smoke) imports.Add("Imports System.Linq");
var header = options.Concat(imports.Distinct());
// Compile, never execute. Stub the iLogic host and Framework-only serializer,
// active COM lookup and type-library importer APIs absent from .NET 8.
// Keep all builder statements and check VB10 semantics against those signatures.
var smokeMembers = net8 ? """

' --- smoke run: dialogs never open; the first message of the run is recorded, Main() runs on the stub below ---
Private Function InputBox(prompt As String, Optional title As String = "", Optional defaultResponse As String = "") As String
    If prompt.StartsWith("Output folder") Then Return SmokeLog.Folder
    Return ""
End Function
Private Function MsgBox(prompt As Object, Optional buttons As MsgBoxStyle = MsgBoxStyle.OkOnly, Optional title As Object = Nothing) As MsgBoxResult
    SmokeLog.Messages.Add(CStr(prompt))
    Console.WriteLine("MSGBOX: " & CStr(prompt))
    Return MsgBoxResult.Ok
End Function
""" : "";
var serializerStub = net8 ? """
        Public Function Serialize(value As Object) As String
            Return System.Text.Json.JsonSerializer.Serialize(value)
        End Function
        Public Function DeserializeObject(value As String) As Object
            Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(value)
                Return ToValue(doc.RootElement)
            End Using
        End Function
        Private Shared Function ToValue(e As System.Text.Json.JsonElement) As Object
            Select Case e.ValueKind
                Case System.Text.Json.JsonValueKind.Object
                    Dim d As New System.Collections.Generic.Dictionary(Of String, Object)()
                    For Each p In e.EnumerateObject()
                        d(p.Name) = ToValue(p.Value)
                    Next
                    Return d
                Case System.Text.Json.JsonValueKind.Array
                    Dim l As New System.Collections.Generic.List(Of Object)()
                    For Each item In e.EnumerateArray()
                        l.Add(ToValue(item))
                    Next
                    Return l.ToArray()
                Case System.Text.Json.JsonValueKind.String
                    Return e.GetString()
                Case System.Text.Json.JsonValueKind.True
                    Return True
                Case System.Text.Json.JsonValueKind.False
                    Return False
                Case System.Text.Json.JsonValueKind.Number
                    Dim i As Integer
                    If e.TryGetInt32(i) Then Return i
                    Return e.GetDecimal()
                Case Else
                    Return Nothing
            End Select
        End Function
""" : """
        Public Function Serialize(value As Object) As String
            Throw New NotSupportedException()
        End Function
        Public Function DeserializeObject(value As String) As Object
            Throw New NotSupportedException()
        End Function
""";
var smokeStubs = net8 ? """
Public Class SmokeLog
    Public Shared Messages As New System.Collections.Generic.List(Of String)()
    Public Shared Folder As String = ""
    Public Shared Reached As Boolean = False
End Class
Public Class SmokeStopException
    Inherits Exception
    Public Sub New()
        MyBase.New("SMOKE-STOP: reached Inventor document creation")
    End Sub
End Class
' Only what the rule touches before its first call that makes or opens an Inventor document (Inventor 2016 = major 20).
Public Class SmokeVersion
    Public ReadOnly Property Major As Integer
        Get
            Return 20
        End Get
    End Property
    Public ReadOnly Property DisplayVersion As String
        Get
            Return "2016"
        End Get
    End Property
    Public ReadOnly Property BuildIdentifier As String
        Get
            Return "smoke"
        End Get
    End Property
End Class
Public Class SmokeAddIn
    Public ReadOnly Property Activated As Boolean
        Get
            Return True
        End Get
    End Property
    Public Sub Activate()
    End Sub
End Class
Public Class SmokeAddIns
    Public Function ItemById(id As String) As Object
        Return New SmokeAddIn()
    End Function
End Class
Public Class SmokeFileManager
    Public Function GetTemplateFile(docType As Object, Optional system As Object = Nothing) As String
        Return ""
    End Function
End Class
Public Class SmokeOptions
    Public Property UserName As String
End Class
Public Class SmokeDocuments
    Public Function Add(docType As Object, template As Object, visible As Object) As Object
        SmokeLog.Reached = True
        Throw New SmokeStopException()
    End Function
End Class
Public Class SmokeApp
    Public ReadOnly Property SoftwareVersion As Object
        Get
            Return New SmokeVersion()
        End Get
    End Property
    Public ReadOnly Property TransientGeometry As Object
        Get
            Return New Object()
        End Get
    End Property
    Public ReadOnly Property ApplicationAddIns As Object
        Get
            Return New SmokeAddIns()
        End Get
    End Property
    Public ReadOnly Property FileManager As Object
        Get
            Return New SmokeFileManager()
        End Get
    End Property
    Public ReadOnly Property GeneralOptions As Object
        Get
            Return New SmokeOptions()
        End Get
    End Property
    Public ReadOnly Property Documents As Object
        Get
            Return New SmokeDocuments()
        End Get
    End Property
    Public Property SilentOperation As Boolean
End Class
""" : "";
var mainAt = body.FindIndex(line => line.StartsWith("Sub Main("));
if (ilogic2025 && mainAt < 0) throw new Exception("No Sub Main() in the rule");
var classOpen = "\nPublic Class FixtureRule\nPrivate ThisApplication As Object\n";
var inventor2025Stubs = """

Namespace Inventor
    Public Class Path
    End Class
    Public Class File
    End Class
    Public Enum FileOptions
        kNone = 0
    End Enum
    Public Class Environment
    End Class
End Namespace
""";
var wrapped = ilogic2025
    ? string.Join("\n", header) + "\nImports Inventor\n" + string.Join("\n", body.Take(mainAt)) + classOpen +
      string.Join("\n", body.Skip(mainAt)) + smokeMembers + "\nEnd Class\n" + inventor2025Stubs + "\n"
    : string.Join("\n", header) + (solidEdge ? "\n" : classOpen) +
      string.Join("\n", body) + (solidEdge ? "\n" : smokeMembers + "\nEnd Class\n");
var source = wrapped + smokeStubs + "\n" + """
Namespace System.Web.Script.Serialization
    Public Class JavaScriptSerializer
        Public Property MaxJsonLength As Integer
""" + "\n" + serializerStub + "\n" + """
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
if (program) source = System.Text.RegularExpressions.Regex.Replace(source, @"(?<![\w.])(MsgBox|InputBox)\(", "FrameworkDialogs.$1(") + "\n" + """
Public Module FrameworkDialogs
    Public Function MsgBox(prompt As Object, Optional buttons As MsgBoxStyle = MsgBoxStyle.OkOnly, Optional title As Object = Nothing) As MsgBoxResult
        Throw New NotSupportedException()
    End Function
    Public Function InputBox(prompt As String, Optional title As String = "", Optional defaultResponse As String = "") As String
        Throw New NotSupportedException()
    End Function
End Module
Namespace System.Windows.Forms
    Public Enum DialogResult
        None = 0
        OK = 1
        Cancel = 2
    End Enum
    Public Class OpenFileDialog
        Implements IDisposable
        Public Property Title As String
        Public Property Filter As String
        Public Property CheckFileExists As Boolean
        Public Property FileName As String
        Public Function ShowDialog() As DialogResult
            Throw New NotSupportedException()
        End Function
        Public Sub Dispose() Implements IDisposable.Dispose
        End Sub
    End Class
End Namespace
""";
// iLogic rules compile against the .NET Framework 4.5 reference assemblies (grammar.sh: NETFX45_REFS), as Inventor 2016 runs
// them; System.Web.Extensions stays stubbed above. Without them an iLogic rule is refused, never checked against .NET 8.
var netfx = Environment.GetEnvironmentVariable("NETFX45_REFS");
IEnumerable<MetadataReference> refs;
if (!solidEdge && !net8) {
    if (string.IsNullOrEmpty(netfx) || !File.Exists(Path.Combine(netfx, "mscorlib.dll")))
        throw new Exception("NETFX45_REFS (the .NET Framework 4.5 reference assemblies) is required to check an iLogic rule");
    refs = Directory.GetFiles(netfx, "*.dll")
        // Not assemblies: the Enterprise Services wrapper module and thunk ship in the reference package but cannot be referenced.
        .Where(p => !new[] { "System.Web.Extensions.dll", "System.EnterpriseServices.Wrapper.dll", "System.EnterpriseServices.Thunk.dll" }
            .Contains(Path.GetFileName(p), StringComparer.OrdinalIgnoreCase))
        .Select(p => (MetadataReference)MetadataReference.CreateFromFile(p));
} else {
    refs = ((string)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!).Split(Path.PathSeparator)
        .Select(p => (MetadataReference)MetadataReference.CreateFromFile(p));
}
var tree = VisualBasicSyntaxTree.ParseText(source, options: new VisualBasicParseOptions(Microsoft.CodeAnalysis.VisualBasic.LanguageVersion.VisualBasic10), path: path + (solidEdge ? " (VB10 Framework host stubs)" : smoke ? " (iLogic smoke wrapper)" : ilogic2025 ? " (Inventor 2025 iLogic wrapper)" : " (iLogic stub wrapper)"));
var compilation = VisualBasicCompilation.Create("FixtureRule", new[] { tree }, refs,
    new VisualBasicCompilationOptions(OutputKind.DynamicallyLinkedLibrary, optionStrict: OptionStrict.Off));
using var output = new MemoryStream();
var result = compilation.Emit(output);
foreach (var d in result.Diagnostics.Where(d => d.Severity == DiagnosticSeverity.Error)) Console.Error.WriteLine(d);
if (!result.Success) return 1;
if (smoke) return RunSmoke(output.ToArray(), path);
Console.WriteLine((ilogic2025 ? "PASS Roslyn VB.NET compile as Inventor 2025 wraps it: " : "PASS Roslyn VB.NET compile: ") + path);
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

// Runs FixtureRule.Main() with no FIXTURE_* variable set. PASS: the run ends at the stub's document-creation stop or at a
// deliberate preflight stop message ("Stopped before recipe 1: ..."). FAIL: Main throws, or any other message (the rule shows an
// unexpected exception's text in a message box).
static int RunSmoke(byte[] image, string path) {
    foreach (System.Collections.DictionaryEntry v in Environment.GetEnvironmentVariables())
        if (((string)v.Key).StartsWith("FIXTURE_", StringComparison.OrdinalIgnoreCase)) Environment.SetEnvironmentVariable((string)v.Key, null);
    var asm = System.Reflection.Assembly.Load(image);
    var log = asm.GetType("SmokeLog")!;
    var folder = Path.Combine(Path.GetTempPath(), "fixture-smoke-" + Guid.NewGuid().ToString("N"));
    Directory.CreateDirectory(folder);
    log.GetField("Folder")!.SetValue(null, folder);
    var all = System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance;
    var rule = Activator.CreateInstance(asm.GetType("FixtureRule")!)!;
    rule.GetType().GetField("ThisApplication", all)!.SetValue(rule, Activator.CreateInstance(asm.GetType("SmokeApp")!));
    try {
        var task = Task.Run(() => rule.GetType().GetMethod("Main", all)!.Invoke(rule, null));
        if (!task.Wait(TimeSpan.FromSeconds(120))) { Console.Error.WriteLine("FAIL smoke run: Main() did not finish in 120 seconds: " + path); return 1; }
    } catch (Exception e) {
        Console.Error.WriteLine("FAIL smoke run: Main() threw before any Inventor call finished: " + path);
        Console.Error.WriteLine((e is AggregateException a ? a.InnerException! : e).ToString());
        return 1;
    } finally {
        try { Directory.Delete(folder, true); } catch (Exception) { }
    }
    var messages = (List<string>)log.GetField("Messages")!.GetValue(null)!;
    var reached = (bool)log.GetField("Reached")!.GetValue(null)!;
    var unexpected = messages.Where(m => !m.StartsWith("Stopped before recipe 1: ", StringComparison.Ordinal)).ToList();
    if (unexpected.Count > 0) { Console.Error.WriteLine("FAIL smoke run: unexpected message from Main(): " + path + "\n" + string.Join("\n", unexpected)); return 1; }
    if (!reached && messages.Count == 0) { Console.Error.WriteLine("FAIL smoke run: Main() ended without reaching document creation or a preflight stop: " + path); return 1; }
    Console.WriteLine("PASS smoke run (FIXTURE_* unset): " + (reached ? "reached Inventor document creation" : "stopped in preflight") + ": " + path);
    return 0;
}
