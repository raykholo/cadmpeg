import org.antlr.v4.runtime.*;
import java.util.Arrays;
import java.util.regex.Pattern;

// Java implementations of the semantic-predicate API expected by the pinned grammar.
abstract class VBABaseParser extends Parser {
    VBABaseParser(TokenStream input) { super(input); }
    int TokenTypeAtRelativePosition(int n) { return _input.LA(n); }
    Token TokenAtRelativePosition(int n) { return _input.LT(n); }
    String TextOf(Token t) { return t.getText(); }
    boolean MatchesRegex(String s, String regex) { return Pattern.compile(regex).matcher(s).find(); }
    boolean EqualsString(String s, String... choices) { return Arrays.asList(choices).contains(s); }
    boolean EqualsStringIgnoringCase(String s, String... choices) {
        return Arrays.stream(choices).anyMatch(s::equalsIgnoreCase);
    }
    boolean IsTokenType(int n, int... choices) { return Arrays.stream(choices).anyMatch(x -> x == n); }
}
