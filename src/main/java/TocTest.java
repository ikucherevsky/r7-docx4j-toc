import java.io.File;
import java.util.*;
import java.util.regex.Pattern;
import org.docx4j.TraversalUtil;
import org.docx4j.XmlUtils;
import org.docx4j.openpackaging.packages.WordprocessingMLPackage;
import org.docx4j.wml.*;

public class TocTest {
    static final Pattern REF = Pattern.compile("(?i)^PAGEREF\\s+\"?([^\"\\s]+)\"?(?:\\s.*)?$");
    static class Field {
        StringBuilder code = new StringBuilder();
        boolean result, toc;
        String bookmark;
        List<Text> values = new ArrayList<>();
    }
    static Map<String,List<Text>> refs(WordprocessingMLPackage doc) {
        var found = new LinkedHashMap<String,List<Text>>();
        var stack = new ArrayDeque<Field>();
        new TraversalUtil(doc.getMainDocumentPart().getContent(), new TraversalUtil.CallbackImpl() {
            public List<Object> apply(Object node) {
                Object v = XmlUtils.unwrap(node);
                if (v instanceof FldChar fc) {
                    switch (fc.getFldCharType()) {
                        case BEGIN -> stack.push(new Field());
                        case SEPARATE -> {
                            Field f = stack.element();
                            f.result = true;
                            String code = f.code.toString().strip();
                            f.toc = code.matches("(?i)TOC(?:\\s.*)?");
                            var m = REF.matcher(code);
                            if (m.matches() && stack.stream().anyMatch(x -> x.toc)) f.bookmark = m.group(1);
                        }
                        case END -> {
                            Field f = stack.pop();
                            if (f.bookmark != null) {
                                if (f.values.size()!=1) throw new IllegalStateException("Expected one text result for "+f.bookmark);
                                found.computeIfAbsent(f.bookmark,k -> new ArrayList<>()).add(f.values.get(0));
                            }
                        }
                    }
                } else if (v instanceof Text t && !stack.isEmpty()) {
                    Field f = stack.element();
                    if (!f.result) f.code.append(t.getValue());
                    else if (f.bookmark!=null) f.values.add(t);
                }
                return null;
            }
        });
        if (!stack.isEmpty() || found.isEmpty()) throw new IllegalStateException("Invalid or missing TOC fields");
        return found;
    }
    public static void main(String[] args) throws Exception {
        var original = WordprocessingMLPackage.load(new File("input.docx"));
        var dst = refs(original);
        var src = refs(WordprocessingMLPackage.load(new File("result.docx")));
        if (!dst.keySet().equals(src.keySet())) throw new IllegalStateException("Bookmark mismatch");
        for (String id : dst.keySet()) {
            String page = src.get(id).get(0).getValue();
            if (!page.matches("[0-9]+") || src.get(id).stream().anyMatch(t -> !page.equals(t.getValue())))
                throw new IllegalStateException("Invalid page for "+id);
            dst.get(id).forEach(t -> t.setValue(page));
            System.out.println(id+" -> "+page);
        }
        original.save(new File("TOC-merged.docx"));
    }
}
