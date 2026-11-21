import org.antlr.v4.runtime.*;
import org.antlr.v4.runtime.tree.*;
import java.util.*;

public class ParseVba {
    // Rubberduck deliberately accepts keywords in identifier positions for editor recovery.
    // Reject reserved declaration names as specified by MS-VBAL 3.3.5.2; member
    // accesses remain unrestricted (e.g. stream.Type and stream.Close are legal).
    static final Set<String> RESERVED = new HashSet<>(Arrays.asList((
        "call case close const declare defbool defbyte defcur defdate defdbl defint deflng " +
        "deflnglng deflngptr defobj defsng defstr defvar dim do else elseif end endif enum " +
        "erase event exit for friend function get global gosub goto if implements input let " +
        "lock loop lset next on open option print private public put raiseevent redim resume " +
        "return rset seek select set static stop sub type unlock wend while with write rem " +
        "any as byref byval each in new shared until withevents optional paramarray preserve " +
        "spc tab then to addressof and eqv imp is like mod not or typeof xor " +
        "abs cbool cbyte ccur cdate cdbl cdec cint clng clnglng clngptr csng cstr cvar cverr " +
        "date debug doevents fix int len lenb me pset scale sgn string array circle inputb " +
        "lbound ubound boolean byte currency double integer long longlong longptr single " +
        "variant true false nothing empty null attribute lineinput cdecl decimal defdec"
    ).split(" ")));
    public static void main(String[] args) throws Exception {
        final int[] errors = {0};
        BaseErrorListener diagnostic = new BaseErrorListener() {
            public void syntaxError(Recognizer<?, ?> r, Object symbol, int line, int column,
                                    String message, RecognitionException e) {
                System.err.printf("%s:%d:%d: %s%n", args[0], line, column + 1, message);
                errors[0]++;
            }
        };
        VBALexer lexer = new VBALexer(CharStreams.fromPath(java.nio.file.Path.of(args[0])));
        lexer.removeErrorListeners(); lexer.addErrorListener(diagnostic);
        VBAParser parser = new VBAParser(new CommonTokenStream(lexer));
        parser.removeErrorListeners(); parser.addErrorListener(diagnostic);
        ParseTree tree = parser.startRule(); // Includes EOF: never silently accept a prefix.
        if (errors[0] != 0) System.exit(1);
        ParseTreeWalker.DEFAULT.walk(new VBAParserBaseListener() {
            void check(ParserRuleContext ctx) {
                String name = ctx.getText().toLowerCase(Locale.ROOT).replaceFirst("[$%&^!#@]$", "");
                if (RESERVED.contains(name) || name.startsWith("vb_")) {
                    diagnostic.syntaxError(parser, ctx.start, ctx.start.getLine(),
                        ctx.start.getCharPositionInLine(), "reserved declaration identifier: " + name, null);
                }
            }
            public void enterDeclareStmt(VBAParser.DeclareStmtContext c) { check(c.identifier()); }
            public void enterEnumerationStmt(VBAParser.EnumerationStmtContext c) { check(c.identifier()); }
            public void enterEnumerationStmt_Constant(VBAParser.EnumerationStmt_ConstantContext c) { check(c.identifier()); }
            public void enterEventStmt(VBAParser.EventStmtContext c) { check(c.identifier()); }
            public void enterUdtDeclaration(VBAParser.UdtDeclarationContext c) { check(c.untypedIdentifier()); }
            public void enterVariableSubStmt(VBAParser.VariableSubStmtContext c) { check(c.identifier()); }
            public void enterConstSubStmt(VBAParser.ConstSubStmtContext c) { check(c.identifier()); }
            public void enterArg(VBAParser.ArgContext c) { check(c.unrestrictedIdentifier()); }
            public void enterFunctionName(VBAParser.FunctionNameContext c) { check(c.identifier()); }
            public void enterSubroutineName(VBAParser.SubroutineNameContext c) { check(c.identifier()); }
        }, tree);
        if (errors[0] != 0) System.exit(1);
        System.out.println("PASS VBA grammar + reserved declaration names: " + args[0]);
    }
}
