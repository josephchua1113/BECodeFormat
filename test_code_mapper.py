"""Tests for code_mapper.py. Run in the same folder:  python -m unittest -v test_code_mapper

Every test builds a tiny Java project, runs the whole script and reads the Excel file back.
"""
import contextlib
import io
import tempfile
import unittest
from pathlib import Path

import openpyxl

import code_mapper as mapper

SPRING = '<beans xmlns="http://www.springframework.org/schema/beans">%s</beans>'
URLS = ('<bean class="org.springframework.web.servlet.handler.SimpleUrlHandlerMapping">'
        '<property name="mappings"><props>%s</props></property></bean>')


def run(files):
    """files: {path: text}. A bare 'pkg/Name' key becomes src/main/java/pkg/Name.java."""
    with tempfile.TemporaryDirectory() as folder:
        root = Path(folder) / "repo"
        for name, text in files.items():
            if "." not in name:
                text = f"package {name.rpartition('/')[0].replace('/', '.')};\n{text}"
                name = f"src/main/java/{name}.java"
            path = root / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(text, encoding="utf-8")
        mapper.REPOSITORY_FOLDER, mapper.OUTPUT_FOLDER = str(root), str(Path(folder) / "out")
        mapper.ADD_CONTROLLER_COLUMNS = mapper.ADD_EVIDENCE_COLUMN = True
        mapper.warnings.clear()
        log = io.StringIO()
        with contextlib.redirect_stdout(log):
            mapper.main()
        book = openpyxl.load_workbook(next((Path(folder) / "out").glob("*.xlsx")))
        tabs = [[dict(zip([c.value for c in ws[1]], [c.value for c in row])) for row in ws.iter_rows(min_row=2)]
                for ws in book]
    return Result(tabs[0], tabs[1], log.getvalue())


class Result:
    def __init__(self, files, endpoints, log):
        self.files, self.endpoints, self.log = files, endpoints, log

    def file(self, name):
        return next(f for f in self.files if f["Filename"].rsplit(".", 1)[0] == name or f["Filename"] == name)

    def kind(self, name):
        return self.file(name)["Classification"]

    def status(self, name):
        return self.file(name)["Mapped / Unmapped"]

    def row(self, url="/x"):
        return next(e for e in self.endpoints if e["URL"] == url)


def rest(body, extra=""):
    return f"{extra}\n@RestController public class Api {{ {body} }}"


class Classification(unittest.TestCase):
    def test_filename_decides(self):
        names = {"OrderController": "Controller", "OrderDao": "DAO", "OrderDAOImpl": "DAO", "OrderRepository": "DAO",
                 "OrderRequest": "Data Request", "OrderResponseDTO": "Data Response", "AppConfig": "Config",
                 "OrderBuilder": "Builder", "DbSchema": "DB Schema", "DateUtils": "Util", "StringUtil": "Util",
                 "OrderProcessor": "Processor", "OrderMapper": "Mapper", "OrderCommand": "Command",
                 "OrderCommandHandler": "Command", "OrderService": "Service", "OrderServiceImpl": "Service"}
        r = run({f"a/{n}": f"class {n} {{}}" for n in names})
        self.assertEqual(names, {n: r.kind(n) for n in names})

    def test_ending_must_be_a_word_and_at_the_end(self):
        names = ("Abutil", "Subcommand", "ServiceException", "UtilityPole", "Impl")
        r = run({f"a/{n}": f"class {n} {{}}" for n in names})
        self.assertEqual({None}, {r.kind(n) for n in names})

    def kinds(self, names, code="class %s {}"):
        r = run({n: code % n.rsplit("/", 1)[-1] for n in names})
        return {n: r.kind(n.rsplit("/", 1)[-1]) for n in names}

    def test_error_request_response_anywhere_in_the_name(self):
        want = {"a/TokenRequestBody": "Data Request", "a/RequestToken": "Data Request", "a/TokenResponseBody": "Data Response",
                "a/ResponseDTO": "Data Response", "a/ErrorCode": "Error", "a/ApiErrorDetail": "Error", "a/HTTPError": "Error",
                "a/ERROR_CODES": "Error", "a/ErrorsList": "Error", "a/ErrorStatus": "Error", "a/RequestScope": "Data Request",
                "a/PayReq": "Data Request"}
        self.assertEqual(want, self.kinds(want))

    def test_part_of_another_word_does_not_count(self):
        want = dict.fromkeys(("a/Terrorist", "a/RequestedItem", "a/Correspondence", "a/Responsebility"))
        self.assertEqual(want, self.kinds(want))

    def test_two_words_take_the_first_in_the_list(self):
        want = {"a/RequestErrorInfo": "Error", "a/RequestResponseLog": "Data Request"}
        self.assertEqual(want, self.kinds(want))

    def test_error_response_is_a_type_of_its_own(self):
        want = {"a/ErrorResponse": "Error Response", "a/ApiErrorResponseBody": "Error Response", "a/ResponseError": "Error Response",
                "a/ErrorService": "Error Response", "a/ErrorServiceImpl": "Error Response", "a/ErrorLogService": "Error Response",
                "a/ErrorCode": "Error", "a/ErrorMapper": "Mapper", "a/ErrorResponseMapper": "Mapper",
                "a/RequestService": "Service", "a/TokenResponse": "Data Response", "a/TerrorService": "Service"}
        self.assertEqual(want, self.kinds(want))

    def test_another_ending_wins_over_words_and_entity_rules(self):
        want = {"a/RequestMapper": "Mapper", "a/ErrorMapper": "Mapper", "a/ResponseBuilder": "Builder",
                "a/TpibUserRepository": "DAO", "a/entity/DateUtil": "Util"}
        self.assertEqual(want, self.kinds(want))
        mapper.ENDING_WINS = False
        try:
            self.assertEqual({"a/RequestMapper": "Data Request", "a/ErrorMapper": "Error", "a/ResponseBuilder": "Data Response",
                              "a/TpibUserRepository": "Entity", "a/entity/DateUtil": "Entity"}, self.kinds(want))
        finally:
            mapper.ENDING_WINS = True

    def test_entity_by_folder_prefix_and_ending(self):
        want = {"a/entity/Card": "Entity", "a/Entities/sub/Account": "Entity", "a/TpibUser": "Entity", "a/TPIB_CARD": "Entity",
                "a/tpibLimit": "Entity", "a/CardEntity": "Entity", "a/entity/RequestLog": "Entity", "a/TpibErrorLog": "Entity",
                "a/MyTpib": None, "a/identity/Person": None}
        self.assertEqual(want, self.kinds(want))

    def test_entity_annotation_settles_it(self):
        want = {"a/SystemConfig": "Entity", "a/entity/JobProcessor": "Entity", "a/Plain": "Entity"}
        self.assertEqual(want, self.kinds(want, "@Entity @Table class %s {}"))

    def test_word_and_entity_rules_are_for_java_files(self):
        r = run({"error-pages.xml": "<web-app/>", "tpib_user.sql": "", "entity/readme.md": ""})
        self.assertEqual(["Config", "DB Schema", None], [r.kind(n) for n in ("error-pages", "tpib_user", "readme")])

    def test_not_identified_is_blank(self):
        r = run({"a/Plain": "class Plain {}", "a/Broken": "clas Broken {}", "readme.md": "", "data.xml": "<rows/>",
                 "bad.xml": "<beans><"})
        self.assertEqual({None}, {f["Classification"] for f in r.files})

    def test_code_evidence_when_the_filename_does_not_tell(self):
        r = run({"a/Api": rest('@PostMapping("/x") public Out x(@RequestBody In in){return s.go(in);} Store s;'),
                 "a/In": "class In {}", "a/Out": "class Out {}", "a/Doc": "@Service class Doc {}",
                 "a/Store": "@Repository class Store { Out go(In i){return null;} }",
                 "a/Jdbc": "class Jdbc { private JdbcTemplate t; }", "a/Setup": "@Configuration class Setup {}"})
        self.assertEqual(["Controller", "Data Request", "Data Response", "Service", "DAO", "DAO", "Config"],
                         [r.kind(n) for n in ("Api", "In", "Out", "Doc", "Store", "Jdbc", "Setup")])

    def test_same_class_as_request_and_response_keeps_both(self):
        r = run({"a/Api": rest('@PostMapping("/x") public Doc x(@RequestBody Doc d){return d;}'), "a/Doc": "class Doc {}"})
        self.assertEqual("Data Request, Data Response", r.kind("Doc"))

    def test_other_file_types(self):
        r = run({"beans.xml": SPRING % "", "app.yml": "a: 1", "create_tables.sql": "", "Order.hbm.xml": "<hibernate-mapping/>",
                 "Orders.xml": '<mapper namespace="a.B"/>'})
        self.assertEqual(["Config", "Config", "DB Schema", "DB Schema", "Mapper"], [
            r.kind(n) for n in ("beans", "app", "create_tables", "Order.hbm", "Orders")])

    def test_spring_data_repository_interface(self):
        r = run({"a/Vets": "import org.springframework.data.repository.Repository;\ninterface Vets extends Repository<Vet, Long> {}",
                 "a/Other": "import com.vendor.Repository;\ninterface Other extends Repository<Vet, Long> {}"})
        self.assertEqual(["DAO", None], [r.kind("Vets"), r.kind("Other")])

    def test_rows_are_grouped_by_type_with_blanks_last(self):
        r = run({"a/ZService": "class ZService {}", "a/APlain": "class APlain {}", "a/BUtil": "class BUtil {}",
                 "a/AService": "class AService {}", "a/CUtil": "class CUtil {}", "a/XController": "class XController {}"})
        self.assertEqual(["XController", "AService", "ZService", "BUtil", "CUtil", "APlain"],
                         [f["Filename"][:-5] for f in r.files])

    def test_test_classes_are_not_shown(self):
        r = run({"a/Foo": "class Foo {}", "a/LatestTest": "class LatestTest {}",
                 "src/test/java/a/FooTest.java": "package a; class FooTest {}",
                 "a/FooSpec": "import org.junit.Test;\nclass FooSpec { @Test public void t(){} }"})
        self.assertEqual(["Foo.java", "LatestTest.java"], [f["Filename"] for f in r.files])
        self.assertIn("Test files not shown: 2", r.log)


class ImplClass(unittest.TestCase):
    CALL = '@GetMapping("/x") public String x(){ return svc.go(); }'
    TWO = {"a/Svc": "interface Svc { String go(); }", "a/A1": "@Service class A1 implements Svc {}",
           "a/B1": "@Service class B1 implements Svc {}"}

    def impl(self, field, files):
        r = run({"a/Api": rest(field + self.CALL), **files})
        return r.row()["Impl Class"], r

    def test_two_candidates_are_undetermined(self):
        impl, r = self.impl("@Autowired Svc svc;", self.TWO)
        self.assertEqual("Undetermined (Svc: A1 | B1)", impl)
        self.assertEqual(["Undetermined"] * 2, [r.status("A1"), r.status("B1")])
        self.assertEqual("Mapped", r.status("Svc"))

    def test_qualifier_settles_it(self):
        impl, r = self.impl('@Autowired @Qualifier("b1") Svc svc;', self.TWO)
        self.assertEqual("B1", impl)
        self.assertEqual(["Unmapped", "Mapped"], [r.status("A1"), r.status("B1")])

    def test_unknown_qualifier_is_undetermined(self):
        self.assertIn("Undetermined", self.impl('@Autowired @Qualifier("zz") Svc svc;', self.TWO)[0])

    def test_primary_settles_it(self):
        files = {**self.TWO, "a/A1": "@Primary @Service class A1 implements Svc {}"}
        self.assertEqual("A1", self.impl("@Autowired Svc svc;", files)[0])

    def test_field_created_with_new(self):
        self.assertEqual("B1", self.impl("Svc svc = new B1();", self.TWO)[0])

    def test_no_implementation_in_repository(self):
        self.assertEqual("Undetermined (Svc: no implementation found)",
                         self.impl("Svc svc;", {"a/Svc": "interface Svc { String go(); }"})[0])

    def test_single_implementation(self):
        self.assertEqual("A1", self.impl("Svc svc;", {k: self.TWO[k] for k in ("a/Svc", "a/A1")})[0])

    def test_list_injection_takes_every_bean(self):
        body = '@Autowired List<Svc> all; @GetMapping("/x") public String x(){ all.forEach(s -> s.go()); return ""; }'
        r = run({"a/Api": rest(body), **self.TWO})
        self.assertEqual("A1, B1", r.row()["Impl Class"])
        self.assertEqual("Mapped", r.status("A1"))

    def test_bean_name_defined_twice(self):
        files = {**self.TWO, "a/B1": '@Service("a1") class B1 implements Svc {}'}
        self.assertIn("Undetermined", self.impl('@Autowired @Qualifier("a1") Svc svc;', files)[0])

    def test_dao_called_directly_is_shown_too(self):
        r = run({"a/Api": rest('S s; D d; @GetMapping("/x") public String x(){ d.a(); return s.b(); }'),
                 "a/S": "@Service class S {}", "a/D": "@Repository class D {}"})
        self.assertEqual("D, S", ", ".join(sorted(r.row()["Impl Class"].split(", "))))

    def test_only_the_called_overload_is_followed(self):
        r = run({"a/Api": rest('S s; D d; @GetMapping("/x") public String x(){ return h(1); }'
                               'String h(int a){ return s.b(); } String h(int a, int b){ return d.b(); }'),
                 "a/S": "@Service class S {}", "a/D": "@Service class D {}"})
        self.assertEqual("S", r.row()["Impl Class"])


class DuplicateClasses(unittest.TestCase):
    def test_same_class_in_two_modules(self):
        java = "package b; public class In {}"
        r = run({"m1/src/main/java/b/In.java": java, "m2/src/main/java/b/In.java": java,
                 "m3/src/main/java/a/Api.java": "package a; import b.In;" + rest(
                     '@PostMapping("/x") public String x(@RequestBody In in){return "";}')})
        self.assertEqual({"Undetermined"}, {f["Mapped / Unmapped"] for f in r.files if f["Filename"] == "In.java"})
        self.assertIn("b.In", r.log)

    def test_own_module_wins(self):
        java = "package b; public class In {}"
        r = run({"m1/src/main/java/b/In.java": java, "m2/src/main/java/b/In.java": java,
                 "m1/src/main/java/a/Api.java": "package a; import b.In;" + rest(
                     '@PostMapping("/x") public String x(@RequestBody In in){return "";}')})
        self.assertEqual(["Mapped", "Unmapped"], [f["Mapped / Unmapped"] for f in r.files if f["Filename"] == "In.java"])


class CommandHandlerAnnotation(unittest.TestCase):
    FILES = {"a/Req": "class Req {}", "a/GoCommand": "class GoCommand {}", "a/GoValidator": "class GoValidator {}"}

    def columns(self, files, url="/x"):
        self.result = run({**self.FILES, **files})
        row = self.result.row(url)
        return row["Command Class"], row["Validation"], row["Impl Class"]

    def test_request_is_not_shown_as_validation(self):
        self.assertEqual(("None", "None", "None"), self.columns(
            {"a/Api": rest('@PostMapping("/x") public String x(@Valid @RequestBody Req r, @Min(1) int n){return "";}')}))

    def test_on_the_controller_method_in_every_notation(self):
        for command, validator, want in (
                ('"goCommand"', '"goValidator"', ("goCommand", "goValidator")),
                ('"<goCommand>"', '"< goValidator >"', ("goCommand", "goValidator")),
                ("GoCommand.class", "a.GoValidator.class", ("GoCommand", "GoValidator")),
                ("K.C", '{"v1", "v2"}', ("fromConstant", "v1, v2")),
                ("Gone.C", '""', ("Undetermined (Gone.C)", "None"))):
            java = rest(f'@CommandHandler(command = {command}, validator = {validator}) @PostMapping("/x") public String x(){{return "";}}')
            got = self.columns({"a/Api": java, "a/K": 'class K { static final String C = "fromConstant"; }'})
            self.assertEqual(want, got[:2], command)

    def test_only_the_validator_is_shown(self):
        self.assertEqual("goV", self.columns({"a/Api": rest(
            '@CommandHandler(validator = "goV") @PostMapping("/x") public String x(@Valid Req r){return "";}')})[1])

    def test_on_the_implementation_that_is_called(self):
        files = {"a/Api": rest('Svc s; @PostMapping("/x") public String x(){ return s.go(); }'),
                 "a/Svc": "interface Svc { String go(); }",
                 "a/Real": '@Service @CommandHandler(command = "<go>", validator = "<v>") class Real implements Svc {}'}
        self.assertEqual(("go", "v", "Real"), self.columns(files))
        files["a/Real"] = ('@Service class Real implements Svc { @CommandHandler(command = "go") public String go(){return "";}'
                           ' @CommandHandler(command = "stop") public String stop(){return "";} }')
        self.assertEqual("go", self.columns(files)[0])
        self.assertIn("1 of 2 @CommandHandler", self.result.log)

    BUS = 'Bus bus; @PostMapping("/x") public String x(@RequestBody Req r){ bus.send(%s); return ""; }'

    def test_linked_by_the_command_the_endpoint_sends(self):
        for sent, command in (("new GoCommand()", "GoCommand.class"), ('"go"', '"go"'), ("K.GO", "K.GO")):
            got = self.columns({"a/Api": rest(self.BUS % sent), "a/Bus": "class Bus {}", "a/K": 'class K { static final String GO = "go"; }',
                                "a/H1": f"@CommandHandler(command = {command}, validator = GoValidator.class) class H1 {{}}",
                                "a/H2": '@CommandHandler(command = "other") class H2 {}'})
            self.assertEqual((("GoCommand" if "GoC" in sent else "go"), "GoValidator", "Bus, H1"), got)
            self.assertEqual(["Mapped", "Unmapped", "Mapped"], [self.result.status(n) for n in ("H1", "H2", "GoValidator")])

    def test_linked_by_the_request_type(self):
        self.assertEqual(("go", "v", "Bus, H1"), self.columns({
            "a/Api": rest(self.BUS % "r"), "a/Bus": "class Bus {}",
            "a/H1": '@CommandHandler(command = "go", validator = "v") class H1 implements Handler<Req, Res> {}'}))

    def test_two_handlers_for_one_command_are_undetermined(self):
        got = self.columns({"a/Api": rest(self.BUS % "new GoCommand()"), "a/Bus": "class Bus {}",
                            "a/H1": '@CommandHandler(command = GoCommand.class, validator = "v1") class H1 {}',
                            "a/H2": '@CommandHandler(command = GoCommand.class, validator = "v2") class H2 {}'})
        self.assertEqual(("Undetermined (GoCommand)", "Undetermined (v1 | v2)", "Bus, Undetermined (H1 | H2)"), got)

    def test_without_the_annotation_there_is_no_command(self):
        self.assertEqual("None", self.columns({"a/Api": rest(self.BUS % "new GoCommand()"), "a/Bus": "class Bus {}"})[0])

    def test_validator_bean_named_in_text_is_mapped(self):
        self.columns({"a/Api": rest('@CommandHandler(validator = "goV") @PostMapping("/x") public String x(){return "";}'),
                      "a/GoValidator": '@Component("goV") class GoValidator {}'})
        self.assertEqual("Mapped", self.result.status("GoValidator"))


class CodeLines(unittest.TestCase):
    """The Entity Function and Application Logging columns."""
    API = rest('@CommandHandler(command = PayCommand.class, validator = "v") @PostMapping("/x") public String x(){return "";}')
    PARTS = {"a/entity/Loan": "public class Loan { public Loan next; public void setCode(String c){} public Role getRole(){ return null; } public String getCode(){ return null; } }",
             "a/entity/Role": "public class Role { public String getName(){ return null; } }",
             "a/TpibRate": "public class TpibRate { static int MAX; static void load(){} void fill(int a, int b){} }",
             "a/Plain": "class Plain { void run(){} String getCode(){ return null; } }",
             "a/LoanDao": "import a.entity.*; interface LoanDao { Loan find(int id); java.util.List<Loan> all(); java.util.Optional<Loan> maybe(); void save(Object o); }",
             "a/PayService": "interface PayService { void pay(int a); }"}

    def lines(self, body, members="", extra=None, imports="import a.entity.*;"):
        files = {**self.PARTS, "a/Api": self.API, "a/PayCommand": imports + "\nclass PayCommand { LoanDao dao; %s\n public Object process(Req r) throws Exception {\n%s\n} }"
                 % (members, body), **(extra or {})}
        self.result = run(files)
        row = self.result.row()
        return row["Entity Function"], row["Application Logging"]

    def test_entity_calls_are_whole_lines_in_code_order(self):
        got = self.lines("""
            Plain p = new Plain();
            Loan loan = new Loan();
            try {
                p.run();
                loan.setCode("A;B{"); // note
                p.getCode();
                if (loan.getCode() == null) {
                    dao.save(loan);
                }
            } catch (Exception e) { p.run(); }
            TpibRate.load();""")[0]
        self.assertEqual(["Loan loan = new Loan();", 'loan.setCode("A;B{");', "if (loan.getCode() == null) {", "dao.save(loan);", "TpibRate.load();"],
                         got.split("\n"))

    def test_a_call_over_several_lines_is_one_entry(self):
        got = self.lines("""TpibRate rate = null;
            rate.fill(1, // first
                      2);
            performApplicationLogging("a  b",
                new Object[] { 1,
                  2 },
                "end");""")
        self.assertEqual(("TpibRate rate = null;\nrate.fill(1, 2);", 'performApplicationLogging("a  b", new Object[] { 1, 2 }, "end");'), got)

    def test_every_way_to_hold_an_entity(self):
        for member, code, want in (
                ("Loan f;", "f.setCode(null);", 1), ("Loan f;", "this.f.setCode(null);", 1),
                ("", "dao.find(1).setCode(null);", 1), ("", "var x = dao.find(1); x.setCode(null);", 2),
                ("", "dao.maybe().get().setCode(null);", 1), ("", "for (Loan x : dao.all()) { x.setCode(null); }", 2),
                ("", "Object o = (Loan) r.get();", 1), ("", "java.util.List<Loan> all = dao.all();", 1),
                ("", "dao.all().forEach((Loan x) -> x.setCode(null));", 1), ("", "run(Loan::getCode);", 1),
                ("", "a.entity.Loan x = null;", 1), ("Loan own(){ return null; }", "own().setCode(null);", 1),
                ("", "return dao.find(1);", 1), ("", "Object o = r; if (o instanceof Loan x) { x.setCode(null); }", 2),
                ("", "for (int i = 0; i < TpibRate.MAX; i++) { r.a(); }", 1),
                ("", 'r.log("Loan loan"); /* Loan x; */ // Loan y;', 0), ("", "Loaner x = null; x.go();", 0),
                ("", "ResponseEntity<String> x = null; x.getBody();", 0), ("", "Plain f = null; f.run();", 0),
                ("Loan f;", "Plain f = null; f.run();", 0),
                ("", "for (Loan x : r) { r.a(); } for (Plain x : r) { x.run(); }", 1),
                ("", "var all = dao.all(); all.get(0).setCode(null);", 1), ("", "Loan x = null; r.a(); for (Plain p : r) { x.setCode(null); p.run(); }", 2),
                ("", "{ Plain x = null; x.run(); } { Loan x = null; x.setCode(null); }", 2)):
            got = self.lines(code, member)[0]
            self.assertEqual(want, 0 if got == "None" else len(got.split("\n")), (code, got))

    def test_entity_by_annotation_and_from_a_library(self):
        extra = {"a/Client": "@Entity class Client { void go(){} }"}
        self.assertEqual("Client c = null;\nc.go();", self.lines("Client c = null; c.go();", extra=extra)[0])
        self.assertEqual("TpibOther o = null;\no.go();", self.lines("TpibOther o = null; o.go();", imports="import lib.TpibOther;")[0])
        self.assertEqual("None", self.lines("TpibOtherRepository o = null; o.go(); HttpEntity h; h.go();")[0])

    def test_only_process_and_what_it_calls(self):
        got = self.lines("help();", """void help(){ Loan a = null; performApplicationLogging("h"); }
            void unused(){ Loan b = null; performApplicationLogging("u"); }""")
        self.assertEqual(("Loan a = null;", 'performApplicationLogging("h");'), got)

    def test_logging_calls(self):
        got = self.lines("""performApplicationLogging("1"); this.performApplicationLogging("2");
            helper.performApplicationLogging("3"); // performApplicationLogging("no");
            r.log("performApplicationLogging(x)"); performApplicationLoggingOther();
            String id = performApplicationLogging("4");
            if (performApplicationLogging("5")) { r.a(); }
            performApplicationLogging("1");""", 'String performApplicationLogging(String s){ return performApplicationLogging(s, 1); }')[1]
        self.assertEqual(['performApplicationLogging("1");', 'this.performApplicationLogging("2");', 'helper.performApplicationLogging("3");',
                          'String id = performApplicationLogging("4");', 'if (performApplicationLogging("5")) {', 'performApplicationLogging("1");'],
                         got.split("\n"))

    def test_logging_with_a_block_as_argument(self):
        got = self.lines("""performApplicationLogging(() -> { r.a(); r.b(); }, "x");
            r.run(() -> { performApplicationLogging("in"); });""")[1]
        self.assertEqual('performApplicationLogging(() -> { r.a(); r.b(); }, "x");\nperformApplicationLogging("in");', got)

    IMPL = ("import a.entity.*; @Service %s class PayServiceImpl implements PayService { public void pay(int a){ Loan s = null; performApplicationLogging(\"s\"); deep(); } "
            "void deep(){ s2.pay(); TpibRate.load(); } void other(){ Loan no = null; performApplicationLogging(\"no\"); } "
            "public void pay(int a, int b){ Loan two = null; } }")

    def test_lines_of_the_called_service_functions(self):
        want = ("Loan c = null;\nLoan s = null;\nTpibRate.load();", 'performApplicationLogging("s");')
        extra = {"a/PayServiceImpl": self.IMPL % ""}
        lookup = {**extra, "a/PayServiceImpl": self.IMPL.replace("@Service", '@Service("payBean")') % "",
                  "a/PayService": 'interface PayService { String ID = "payBean"; void pay(int a); }',
                  "a/SlowImpl": "@Service class SlowImpl implements PayService { public void pay(int a){ Loan slow = null; } }"}
        for members, code, files in (
                ("@Autowired PayService s;", "Loan c = null; s.pay(1); s.pay(2);", extra),
                ("PayService svc(){ return null; }", "Loan c = null; svc().pay(1);", extra),
                ("", "Loan c = null; PayService s = (PayService) Ctx.getService(PayService.ID); s.pay(1);", lookup),
                ("", "Loan c = null; PayService s = null; try { s = (PayService) Ctx.getService(PayService.ID); s.pay(1); } catch (Exception e) {}", lookup),
                ("", "Loan c = null; ((PayService) Ctx.getService(PayService.ID)).pay(1);", lookup),
                ("", "Loan c = null; Ctx.getBean(PayService.class).pay(1);", extra)):
            self.assertEqual(want, self.lines(code, members, files), code)

    def test_service_with_two_implementations(self):
        extra = {"a/PayServiceImpl": self.IMPL % "", "a/SlowImpl": "@Service class SlowImpl implements PayService { public void pay(int a){} }"}
        note = "Undetermined (PayService.pay: PayServiceImpl | SlowImpl)"
        self.assertEqual((note, note), self.lines("s.pay(1);", "@Autowired PayService s;", extra))

    def test_a_service_called_by_a_service_is_not_read(self):
        extra = {"a/PayServiceImpl": "@Service class PayServiceImpl implements PayService { DeepService d; public void pay(int a){ d.go(); } }",
                 "a/DeepService": '@Service class DeepService { void go(){ performApplicationLogging("deep"); } }'}
        self.assertEqual(("None", "None"), self.lines("s.pay(1);", "PayService s;", extra))

    def test_process_in_the_parent_class(self):
        base = 'abstract class Base { Object process(Req r){ performApplicationLogging("base"); run(); } abstract void run(); }'
        got = run({**self.PARTS, "a/Api": self.API, "a/Base": base,
                   "a/PayCommand": 'class PayCommand extends Base { void run(){ performApplicationLogging("child"); } }'}).row()
        self.assertEqual('performApplicationLogging("base");\nperformApplicationLogging("child");', got["Application Logging"])
        got = self.lines("super.process(r);", extra={"a/PayCommand": 'class PayCommand extends Base { Object process(Req r){ return 1; } void run(){} }', "a/Base": base})
        self.assertEqual("None", got[1])

    def test_no_process_function_is_reported(self):
        r = run({**self.PARTS, "a/Api": self.API, "a/PayCommand": "class PayCommand { void execute(){ performApplicationLogging(1); } }"})
        self.assertEqual("None", r.row()["Application Logging"])
        self.assertIn("without a process function, so without entity and logging lines: PayCommand", r.log)

    def test_the_method_with_the_annotation(self):
        api = rest('Bus bus; @PostMapping("/x") public String x(){ bus.send(new PayCommand()); return ""; }')
        handler = ("class PayHandler { @CommandHandler(command = PayCommand.class) void on(PayCommand c){ performApplicationLogging(1); } "
                   "void process(){ performApplicationLogging(2); } }")
        r = run({"a/Api": api, "a/Bus": "class Bus {}", "a/PayCommand": "class PayCommand {}", "a/PayHandler": handler})
        self.assertEqual("performApplicationLogging(1);", r.row()["Application Logging"])


class ServiceClass(unittest.TestCase):
    PARTS = {"a/PayService": "interface PayService { void pay(); }", "a/PayDao": "@Repository class PayDao { void save(){} }",
             "a/PayServiceImpl": "@Service class PayServiceImpl implements PayService { public void pay(){} }",
             "a/OtherService": "@Service class OtherService { void other(){} }"}
    API = rest('@CommandHandler(command = %s, validator = "v") @PostMapping("/x") public String x(){return "";}')
    BODY = "PayService s; PayDao d; void execute(){ s.pay(); d.save(); }"

    def services(self, files):
        self.result = run({**self.PARTS, **files})
        row = self.result.row()
        return row["Service Class"], row["Impl Class"]

    def test_called_in_the_class_named_by_command(self):
        for value in ("PayCommand.class", '"payCommand"', '"<PayCommand>"'):
            self.assertEqual(("PayService", "PayServiceImpl"), self.services(
                {"a/Api": self.API % value, "a/PayCommand": "@Component class PayCommand { %s }" % self.BODY}), value)
            self.assertEqual("Mapped", self.result.status("PayServiceImpl"), value)

    def test_called_in_the_class_with_the_annotation(self):
        api = rest('Bus bus; @PostMapping("/x") public String x(){ bus.send(new PayCommand()); return ""; }')
        self.assertEqual(("PayService", "Bus, PayHandler, PayServiceImpl"), self.services(
            {"a/Api": api, "a/Bus": "class Bus {}", "a/PayCommand": "class PayCommand { int amount; }",
             "a/PayHandler": "@CommandHandler(command = PayCommand.class) class PayHandler { %s }" % self.BODY}))

    def test_only_the_annotated_method_counts(self):
        api = rest('Bus bus; @PostMapping("/x") public String x(){ bus.send(new PayCommand()); return ""; }')
        handler = ("class PayHandler { PayService s; OtherService o; @CommandHandler(command = PayCommand.class) "
                   "void a(){ s.pay(); } void b(){ o.other(); } }")
        self.assertEqual("PayService", self.services({"a/Api": api, "a/Bus": "class Bus {}", "a/PayCommand": "class PayCommand {}",
                                                      "a/PayHandler": handler})[0])

    def test_service_called_through_the_parent_class(self):
        self.assertEqual("PayService", self.services({
            "a/Api": self.API % "PayCommand.class", "a/PayCommand": "class PayCommand extends Base {}",
            "a/Base": "abstract class Base { PayService s; void execute(){ s.pay(); } }"})[0])

    def test_two_implementations_are_undetermined(self):
        self.assertEqual(("PayService", "Undetermined (PayService: PayServiceImpl | SlowImpl)"), self.services(
            {"a/Api": self.API % "PayCommand.class", "a/PayCommand": "@Component class PayCommand { %s }" % self.BODY,
             "a/SlowImpl": "@Service class SlowImpl implements PayService {}"}))

    def test_every_way_to_reach_a_service_inside_a_try_block(self):
        """For example LoanQuoteCommand using PriceCheckService in process()."""
        service = {"b/PriceCheckService": "public interface PriceCheckService { Res check(Req r); }",
                   "b/PriceCheckServiceImpl": "@Service public class PriceCheckServiceImpl implements PriceCheckService {}"}
        for member, code, args in (
                ("@Autowired private PriceCheckService s;", "res = s.check(r);", ""),
                ("@Autowired private PriceCheckService s;", "res = retry(() -> s.check(r));", ""),
                ("@Autowired private PriceCheckService s;", "res = helper.run(s, r);", ""),
                ("private b.PriceCheckService s;", "res = s.check(r);", ""),
                ("ObjectProvider<PriceCheckService> s;", "res = s.getObject().check(r);", ""),
                ("PriceCheckService svc(){ return null; }", "res = svc().check(r);", ""),
                ("", "res = s.check(r);", ", PriceCheckService s"),
                ("", "PriceCheckService s = Factory.get(); res = s.check(r);", ""),
                ("", "PriceCheckService s = new PriceCheckServiceImpl(); res = s.check(r);", ""),
                ("", 'PriceCheckService s = (PriceCheckService) ctx.getBean("priceCheckServiceImpl"); s.check(r);', ""),
                ("", "res = ctx.getBean(PriceCheckService.class).check(r);", ""),
                ("", "res = PriceCheckService.check(r);", ""),
                ("", "try (PriceCheckService s = f.open()) { res = s.check(r); }", "")):
            command = f"""import b.*;
                public class LoanQuoteCommand extends BaseCommand<Req, Res> {{ {member}
                  @Override public Res process(Req r{args}) throws Exception {{ Res res = null;
                    try {{ {code} }} catch (Exception e) {{ log.error("x", e); throw new RuntimeException(e); }} return res; }} }}"""
            for value in ("LoanQuoteCommand.class", '"<loanQuoteCommand>"'):
                self.assertEqual(("PriceCheckService", "PriceCheckServiceImpl"), self.services(
                    {**service, "a/Api": self.API % value, "a/LoanQuoteCommand": command}), (member, code))

    LOOKUP = """import b.*;
        public class LoanQuoteCommand extends BaseCommand { @Override public Res process(Req r) { try {
          PriceCheckService priceCheckService = (PriceCheckService) BeanFinder.getService(PriceCheckService.BeanKey);
          return priceCheckService.check(r); } catch (Exception e) { throw new RuntimeException(e); } } }"""

    def test_lookup_by_bean_id_constant(self):
        """For example BeanFinder.getService(PriceCheckService.BeanKey)."""
        api = self.API % "LoanQuoteCommand.class"
        java = {"a/Api": api, "a/LoanQuoteCommand": self.LOOKUP,
                "b/PriceCheckService": 'public interface PriceCheckService { String BeanKey = "priceBean"; Res check(Req r); }',
                "b/Fast": "public class Fast implements PriceCheckService {}", "b/Slow": "public class Slow implements PriceCheckService {}"}
        annotated = {**java, "b/Slow": "@Service(PriceCheckService.BeanKey) public class Slow implements PriceCheckService {}"}
        in_xml = {**java, "ctx.xml": SPRING % '<bean id="priceBean" class="b.Slow"/>'}
        for files in (annotated, in_xml):
            self.assertEqual(("PriceCheckService", "Slow"), self.services(files))
            self.assertEqual(["Mapped", "Mapped", "Unmapped"], [self.result.status(n) for n in ("PriceCheckService", "Slow", "Fast")])
            self.assertNotIn("runtime", self.result.log)
        self.assertEqual(("PriceCheckService", "Undetermined (PriceCheckService: Fast | Slow)"), self.services(java))
        self.assertEqual(["Undetermined"] * 2, [self.result.status(n) for n in ("Slow", "Fast")])
        self.assertIn("runtime", self.result.log)
        del java["b/Fast"]
        self.assertEqual(("PriceCheckService", "Slow"), self.services(java))

    def test_lookup_when_the_service_is_in_another_repository(self):
        java = self.LOOKUP.replace("import b.*;", "import com.vendor.PriceCheckService;")
        self.assertEqual("PriceCheckService", self.services(
            {"a/Api": self.API % "LoanQuoteCommand.class", "a/LoanQuoteCommand": java})[0])

    def test_lookup_in_a_controller(self):
        api = rest('@PostMapping("/x") public String x(){ PayService s = (PayService) Beans.getService(PayService.BeanKey); s.pay(); return ""; }')
        self.assertEqual(("None", "PayServiceImpl"), self.services({"a/Api": api,
            "a/PayService": 'interface PayService { String BeanKey = "payServiceImpl"; void pay(); }'}))

    def test_service_from_a_library(self):
        java = "import com.vendor.RateService;\nimport java.util.concurrent.ExecutorService;\nclass PayCommand { RateService r; ExecutorService e; void go(){ r.a(); e.b(); } }"
        self.assertEqual(("RateService", "Undetermined (RateService: no implementation found)"),
                         self.services({"a/Api": self.API % "PayCommand.class", "a/PayCommand": java}))

    def command_file(self, java, extra=None):
        return self.services({"a/Api": self.API % "PayCommand.class", "a/PayCommand": java,
                              "b/RateService": "public interface RateService {}", "b/RateServiceImpl": "public class RateServiceImpl implements RateService {}",
                              "b/Ledger": "@Service public class Ledger {}", "b/RateUtil": "public class RateUtil {}", **(extra or {})})

    def test_every_imported_service_of_the_file_tab(self):
        got = self.command_file("import b.RateService;\nimport b.Ledger;\nimport b.RateUtil;\nclass PayCommand { }")
        self.assertEqual(("Ledger, RateService", "Ledger, RateServiceImpl"), got)
        self.assertEqual(["Service"] * 2, [self.result.kind("Ledger"), self.result.kind("RateService")])
        self.assertEqual("None", self.command_file("import b.RateUtil;\nclass PayCommand { }")[0])

    def test_services_without_an_import_line(self):
        for java, want in (("class PayCommand { Object o = PayService.X; }", "PayService"),
                           ("import b.*;\nclass PayCommand { RateService r; }", "RateService"),
                           ("class PayCommand { b.RateService r; }", "RateService"),
                           ("import static b.RateService.KEY;\nclass PayCommand { }", "RateService"),
                           ("import b.*;\nclass PayCommand { }", "None"),
                           ('class PayCommand { /* PayService */ String s = "PayService"; }', "None")):
            self.assertEqual(want, self.command_file(java)[0], java)

    def test_error_service_is_still_a_service_class(self):
        extra = {"b/ErrorService": "public interface ErrorService {}", "b/ErrorServiceImpl": "@Service public class ErrorServiceImpl implements ErrorService {}"}
        self.assertEqual(("ErrorService", "ErrorServiceImpl"), self.command_file("import b.ErrorService;\nclass PayCommand { }", extra))
        self.assertEqual("Error Response", self.result.kind("ErrorService"))

    def test_only_services_of_the_file_tab_count(self):
        extra = {"b/AuditMapper": "@Service public class AuditMapper {}"}
        self.assertEqual("None", self.command_file("import b.AuditMapper;\n@Service class PayCommand { AuditMapper m; }", extra)[0])

    def test_the_command_is_not_its_own_service(self):
        extra = {"a/BaseService": "abstract class BaseService { }"}
        self.assertEqual("None", self.command_file("class PayCommand extends BaseService { }", extra)[0])

    def test_command_used_without_the_annotation(self):
        for body in ("c.run();", "bus.send(new PayCommand());", "bus.run(PayCommand.class);"):
            api = rest('PayCommand c; @PostMapping("/x") public String x(){ %s return ""; }' % body)
            got = self.services({"a/Api": api, "a/PayCommand": "class PayCommand { %s }" % self.BODY})
            self.assertEqual("PayService", got[0], body)
            self.assertIn("PayServiceImpl", got[1], body)

    def test_annotated_command_class_mentioned_by_the_endpoint(self):
        api = rest('@PostMapping("/x") public String x(){ bus.run(PayCommand.class); return ""; }')
        self.assertEqual("PayService", self.services({"a/Api": api, "a/PayCommand":
            '@CommandHandler(command = "<PAY>", validator = "<v>") class PayCommand { %s }' % self.BODY})[0])
        self.assertEqual(("PAY", "v"), (self.result.row()["Command Class"], self.result.row()["Validation"]))

    def test_command_class_that_cannot_be_found_or_chosen(self):
        self.assertEqual("Undetermined (gone: command class not found)", self.services({"a/Api": self.API % '"gone"'})[0])
        self.assertEqual("Undetermined (PayCommand: 2 classes match)", self.services(
            {"a/Api": self.API % '"PayCommand"', "b/PayCommand": "class PayCommand {}", "c/PayCommand": "class PayCommand {}"})[0])

    def test_no_service_called(self):
        self.assertEqual("None", self.services({"a/Api": self.API % "PayCommand.class", "a/PayCommand": "class PayCommand {}"})[0])

    def test_service_called_by_the_controller_is_not_from_the_command(self):
        self.assertEqual(("None", "PayServiceImpl"), self.services(
            {"a/Api": rest('PayService s; @PostMapping("/x") public String x(){ s.pay(); return ""; }')}))


class RequestAndResponse(unittest.TestCase):
    def test_api_single_response_is_peeled_off(self):
        wrapper = {"a/ApiSingleResponse": "class ApiSingleResponse<T> { T data; }", "a/ApiListResponse": "class ApiListResponse<T> {}"}
        for returns, body, want in (
                ("ApiSingleResponse<Out>", "null", "Out"), ("ResponseEntity<ApiSingleResponse<Out>>", "null", "Out"),
                ("ApiSingleResponse<List<Out>>", "null", "List<Out>"), ("ApiSingleResponse<String>", "null", "String"),
                ("ResponseEntity<?>", "ResponseEntity.ok(new ApiSingleResponse<>(new Out()))", "Out"),
                ("ApiSingleResponse", "lib.make()", "Undetermined (ApiSingleResponse)"),
                ("ApiListResponse<Out>", "null", "ApiListResponse<Out>")):
            code = f'@GetMapping("/x") public {returns} x(){{ return {body}; }}'
            self.assertEqual(want, self.response(code, wrapper), returns)

    def test_other_wrappers_are_reported(self):
        r = run({"a/Api": rest('@GetMapping("/x") public ApiListResponse<Out> x(){return null;}')})
        self.assertIn("ApiListResponse. Add a name to RESPONSE_WRAPPERS", r.log)

    def response(self, code, files=None):
        return run({"a/Api": rest(code), "a/Out": "class Out {}", "a/Alt": "class Alt {}", **(files or {})}).row()["Response Object"]

    def test_wildcard_resolved_from_code(self):
        self.assertEqual("Out", self.response(
            '@GetMapping("/x") public ResponseEntity<?> x(){ Out o = make(); return ResponseEntity.ok(o); }'))

    def test_wildcard_not_resolvable(self):
        self.assertEqual("Undetermined (ResponseEntity<?>)", self.response(
            '@GetMapping("/x") public ResponseEntity<?> x(){ return ResponseEntity.ok(lib.make()); }'))

    def test_partly_resolvable_says_so(self):
        self.assertEqual("Out, Undetermined (Object)", self.response(
            '@GetMapping("/x") public Object x(){ if (a) return new Out(); return lib.make(); }'))

    def test_empty_body(self):
        self.assertEqual("None", self.response(
            '@GetMapping("/x") public ResponseEntity<?> x(){ return ResponseEntity.noContent().build(); }'))

    def test_method_chain_on_new_object_is_not_that_object(self):
        self.assertEqual("Undetermined (Object)", self.response(
            '@GetMapping("/x") public Object x(){ return new Out().convert(); }'))

    def test_one_name_with_two_types(self):
        self.assertEqual("Undetermined (Object)", self.response(
            '@GetMapping("/x") public Object x(){ if (a) { Out o = f(); return o; } else { Alt o = g(); return o; } }'))

    def test_overloads_with_different_results(self):
        self.assertEqual("Undetermined (Object)", self.response(
            'S s; @GetMapping("/x") public Object x(){ return s.f(q); }',
            {"a/S": "@Service class S { Out f(int a){return null;} Alt f(String a){return null;} }"}))

    def test_type_variable(self):
        self.assertEqual("Undetermined (Object)", self.response(
            'S s; @GetMapping("/x") public Object x(){ return s.f(1); }', {"a/S": "@Service class S { <R> R f(int a){return null;} }"}))

    def test_servlet_response(self):
        self.assertIn("Undetermined", self.response(
            '@GetMapping("/x") public void x(HttpServletResponse r){ r.getWriter().print(1); }'))

    def test_servlet_request(self):
        r = run({"a/Api": rest('@PostMapping("/x") public String x(HttpServletRequest q){ return q.getParameter("a"); }')})
        self.assertIn("Undetermined", r.row()["Request Object"])

    def test_library_parameter_without_annotation(self):
        r = run({"a/Api": "import com.vendor.Lib;" + rest('@PostMapping("/x") public String x(Lib q){ return ""; }')})
        self.assertEqual("Undetermined (Lib)", r.row()["Request Object"])


class Views(unittest.TestCase):
    def web(self, code, files=None):
        return run({"a/Web": f"@Controller class Web {{ {code} }}", **(files or {})})

    def test_view_names(self):
        for code, want in (('return "a/b";', "View: a/b"), ('return ok ? "p" : "q";', "View: p, q"),
                           ('String v = "m"; if (z) v = "n"; return v;', "View: m, n"),
                           ("return pickView();", "View: Undetermined"),
                           ('return "redirect:/o/" + o.getId();', "View: redirect:/o/<o.getId()>"),
                           ('if (z) return "a"; return other.name();', "View: a, Undetermined"),
                           ('return "redirect:/o/" + id;', "View: redirect:/o/<id>")):
            self.assertEqual(want, self.web(f'@GetMapping("/x") String x(){{ {code} }}').row()["Response Object"], code)

    def test_void_handler_uses_the_url_as_view(self):
        self.assertEqual("View: a/form", self.web('@GetMapping("/a/form") void x(Model m){}').row("/a/form")["Response Object"])
        self.assertEqual("View: Undetermined", self.web('@GetMapping("/a/{id}") void x(Model m){}').row("/a/{id}")["Response Object"])

    def test_view_file_needs_resolver(self):
        code, page = '@GetMapping("/x") String x(){ return "a"; }', {"web/jsp/a.jsp": "", "web/jsp/b.jsp": ""}
        resolver = SPRING % ('<bean class="x.InternalResourceViewResolver"><property name="prefix" value="/jsp/"/>'
                             '<property name="suffix" value=".jsp"/></bean>')
        self.assertEqual("Undetermined", self.web(code, page).status("a.jsp"))
        r = self.web(code, {**page, "mvc.xml": resolver})
        self.assertEqual(["Mapped", "Unmapped"], [r.status("a.jsp"), r.status("b.jsp")])


    def test_view_file_with_java_resolver(self):
        r = self.web('@GetMapping("/x") String x(){ return "a"; }', {"web/jsp/a.jsp": "", "a/Mvc":
            '@Configuration class Mvc { public void configureViewResolvers(ViewResolverRegistry r) { r.jsp("/jsp/", ".jsp"); } }'})
        self.assertEqual("Mapped", r.status("a.jsp"))


class MappedStatus(unittest.TestCase):
    API = {"a/Api": rest('@Value("${k.one}") String k; @GetMapping("/x") public String x(){return k;}')}

    def test_no_endpoints_means_nothing_can_be_said(self):
        r = run({"a/Foo": "class Foo {}"})
        self.assertEqual("Undetermined", r.status("Foo"))

    def test_comment_or_import_is_not_a_link(self):
        r = run({"a/Api": "import b.Foo;\n// uses Foo\n" + rest('@GetMapping("/x") public String x(){return "Foo";}'),
                 "b/Foo": "public class Foo {}"})
        self.assertEqual("Unmapped", r.status("Foo"))

    def test_test_code_does_not_map(self):
        r = run({**self.API, "a/Foo": "class Foo {}", "src/test/java/a/T.java": "package a; class T { Foo f; Api a; }"})
        self.assertEqual("Unmapped", r.status("Foo"))

    def test_property_key(self):
        r = run({**self.API, "one.properties": "k.one=1", "two.properties": "k.two=1"})
        self.assertEqual(["Mapped", "Unmapped"], [r.status("one"), r.status("two")])
        r = run({**self.API, "dev.properties": "k.one=1", "prod.properties": "k.one=1"})
        self.assertEqual(["Undetermined"] * 2, [r.status("dev"), r.status("prod")])

    def test_runtime_lookup_is_reported(self):
        r = run({"a/Api": rest('@GetMapping("/x") public Object x(){ return Class.forName(name); }')})
        self.assertIn("runtime", r.log)


class OldSpringXml(unittest.TestCase):
    FORM = {"a/C": 'class C extends SimpleFormController { Svc svc; ModelAndView onSubmit(Object o){ svc.go(); return new ModelAndView(getSuccessView()); } }',
            "a/F": "class F {}", "a/V": "class V implements Validator {}", "a/Svc": "interface Svc {}",
            "a/S1": "class S1 implements Svc {}", "a/S2": "class S2 implements Svc {}"}

    def test_form_controller(self):
        r = run({**self.FORM, "mvc.xml": SPRING % (URLS % '<prop key="/x">c</prop>' + '''
            <bean id="c" class="a.C"><property name="commandClass" value="a.F"/><property name="validator" ref="v"/>
            <property name="successView" value="done"/><property name="svc" ref="s"/></bean>
            <bean id="v" class="a.V"/><bean id="s" class="a.S2"/>''')})
        row = r.row()
        self.assertEqual(("None", "None", "F", "View: done", "S2"), tuple(
            row[c] for c in ("Command Class", "Validation", "Request Object", "Response Object", "Impl Class")))
        self.assertEqual(["Unmapped", "Mapped"], [r.status("S1"), r.status("S2")])
        self.assertEqual("Controller", r.kind("C"))

    def test_bean_id_with_two_definitions(self):
        bean = '<bean id="s" class="a.%s"/>'
        r = run({**self.FORM, "s1.xml": SPRING % (bean % "S1"), "s2.xml": SPRING % (bean % "S2"), "mvc.xml": SPRING % (
            URLS % '<prop key="/x">c</prop>' + '<bean id="c" class="a.C"><property name="svc" ref="s"/></bean>')})
        self.assertIn("Undetermined", r.row()["Impl Class"])
        self.assertIn("'s'", r.log)

    def test_multi_action(self):
        java = {"a/M": 'class M extends MultiActionController { public ModelAndView list(HttpServletRequest q, HttpServletResponse p, F f){ return new ModelAndView("l"); } }',
                "a/F": "class F {}"}
        for prop, want in (("", "F"), ('<property name="methodNameResolver" ref="r"/>', "Undetermined")):
            r = run({**java, "mvc.xml": SPRING % (URLS % '<prop key="/x/list.do">m</prop>' + f'<bean id="m" class="a.M">{prop}</bean>')})
            self.assertEqual(want, r.row("/x/list.do")["Request Object"])


class Endpoints(unittest.TestCase):
    def test_prefix_constants_and_several_paths(self):
        r = run({"a/P": 'class P { static final String B = "/api"; }',
                 "a/Api": '@RestController @RequestMapping(P.B + "/v1") class Api { @GetMapping({"/a", "/b"}) public String x(){return "";} }'})
        self.assertEqual(["/api/v1/a", "/api/v1/b"], [e["URL"] for e in r.endpoints])

    def test_mapping_on_interface(self):
        r = run({"a/I": 'interface I { @PostMapping("/x") Out go(@RequestBody In i); }', "a/In": "class In {}", "a/Out": "class Out {}",
                 "a/C": "@RestController class C implements I { public Out go(In i){return null;} }"})
        self.assertEqual(("In", "Out"), (r.row()["Request Object"], r.row()["Response Object"]))

    def test_default_columns_are_exactly_the_requested_ones(self):
        with tempfile.TemporaryDirectory() as folder:
            (Path(folder) / "repo").mkdir()
            (Path(folder) / "repo" / "=1+1.txt").write_text("")
            mapper.REPOSITORY_FOLDER, mapper.OUTPUT_FOLDER = f"{folder}/repo", f"{folder}/out"
            mapper.ADD_CONTROLLER_COLUMNS = mapper.ADD_EVIDENCE_COLUMN = False
            with contextlib.redirect_stdout(io.StringIO()):
                mapper.main()
            book = openpyxl.load_workbook(next(Path(folder, "out").glob("*.xlsx")))
            self.assertEqual([["Filename", "Classification", "Filepath", "Mapped / Unmapped"],
                              ["URL", "Command Class", "Validation", "Request Object", "Response Object",
                               "Service Class", "Impl Class", "Entity Function", "Application Logging"]],
                             [[c.value for c in ws[1]] for ws in book])
            self.assertEqual("s", book.worksheets[0]["A2"].data_type)


if __name__ == "__main__":
    unittest.main()
