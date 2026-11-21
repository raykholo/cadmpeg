import org.antlr.v4.runtime.*;
abstract class VBABaseLexer extends Lexer {
    VBABaseLexer(CharStream input) { super(input); }
    int CharAtRelativePosition(int n) { return _input.LA(n); }
    boolean IsChar(int n, char... choices) {
        for (char c : choices) if (c == n) return true;
        return false;
    }
}
