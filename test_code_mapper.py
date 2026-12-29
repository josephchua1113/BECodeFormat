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
    def test_name_alone_is_never_enough(self):
        r = run({"a/Api": rest('@GetMapping("/x") public String x(){return "";}'),
                 "a/FooController": "class FooController {}", "a/FooDao": "class FooDao {}",
                 "a/FooRequest": "class FooRequest {}", "a/FooResponse": "class FooResponse {}",
                 "a/FooConfig": "class FooConfig {}"})
        for name in ("FooController", "FooDao", "FooRequest", "FooResponse", "FooConfig"):
            self.assertEqual("Undetermined", r.kind(name), name)
            self.assertIn("name", r.file(name)["Evidence"])

    def test_code_evidence_without_helpful_names(self):
        r = run({"a/Api": rest('@PostMapping("/x") public Out x(@RequestBody In in){return s.go(in);} Store s;'),
                 "a/In": "class In {}", "a/Out": "class Out {}",
                 "a/Store": "@Repository class Store { Out go(In i){return null;} }",
                 "a/Jdbc": "class Jdbc { private JdbcTemplate t; }",
                 "a/Setup": "@Configuration class Setup {}", "a/Plain": "class Plain {}"})
        self.assertEqual(["Controller", "Data Request", "Data Response", "DAO", "DAO", "Config", "Other"],
                         [r.kind(n) for n in ("Api", "In", "Out", "Store", "Jdbc", "Setup", "Plain")])

    def test_same_class_as_request_and_response_keeps_both(self):
        r = run({"a/Api": rest('@PostMapping("/x") public Doc x(@RequestBody Doc d){return d;}'), "a/Doc": "class Doc {}"})
        self.assertEqual("Data Request, Data Response", r.kind("Doc"))

    def test_dao_interface_follows_its_implementation(self):
        r = run({"a/Store": "interface Store {}", "a/S1": "@Repository class S1 implements Store {}"})
        self.assertEqual("DAO", r.kind("Store"))

    def test_spring_data_repository_interface(self):
        r = run({"a/Vets": "import org.springframework.data.repository.Repository;\ninterface Vets extends Repository<Vet, Long> {}",
                 "a/Other": "import com.vendor.Repository;\ninterface Other extends Repository<Vet, Long> {}"})
        self.assertEqual(["DAO", "Other"], [r.kind("Vets"), r.kind("Other")])

    def test_service_with_jdbc_is_not_called_a_dao(self):
        r = run({"a/S": "@Service class S { JdbcTemplate t; }"})
        self.assertEqual("Other", r.kind("S"))

    def test_xml_needs_a_known_root(self):
        r = run({"beans.xml": SPRING % "", "data.xml": "<rows/>", "bad.xml": "<beans><"})
        self.assertEqual(["Config", "Undetermined", "Undetermined"], [r.kind(n) for n in ("beans", "data", "bad")])

    def test_unparsed_java_is_undetermined(self):
        for text in ("clas Api {}", 'class Api { void f() { "'):
            self.assertEqual("Undetermined", run({"a/Api": text}).kind("Api"), text)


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


class CommandAndValidation(unittest.TestCase):
    def test_command_by_name_only_is_undetermined(self):
        r = run({"a/Api": rest('@GetMapping("/x") public String x(){ new GoCommand(); return ""; }'),
                 "a/GoCommand": "class GoCommand {}"})
        self.assertEqual("Undetermined (GoCommand)", r.row()["Command Class"])

    def test_command_with_typed_handler(self):
        r = run({"a/Api": rest('Bus bus; @GetMapping("/x") public String x(){ bus.send(new GoCommand()); return ""; }'),
                 "a/Bus": "class Bus {}", "a/GoCommand": "class GoCommand {}",
                 "a/GoHandler": "@Component class GoHandler implements Handler<GoCommand> {}"})
        self.assertEqual("GoCommand", r.row()["Command Class"])
        self.assertEqual("Bus, GoHandler", r.row()["Impl Class"])

    def test_form_object_is_the_command(self):
        r = run({"a/Api": rest('@PostMapping("/x") public String x(@Valid F f){return "";}'), "a/F": "class F {}"})
        self.assertEqual(("F", "F", "@Valid F"), tuple(r.row()[c] for c in ("Command Class", "Request Object", "Validation")))

    def test_validator_that_validates(self):
        for body, want in (("v.validate(1);", "V1Validator"), ("v.toString();", "Undetermined (V1Validator)")):
            r = run({"a/Api": rest(f'V1Validator v; @GetMapping("/x") public String x(){{ {body} return ""; }}'),
                     "a/V1Validator": "@Component class V1Validator { void validate(Object o){} }"})
            self.assertEqual(want, r.row()["Validation"])

    def test_init_binder_only_applies_to_its_validated_attribute(self):
        java = ('@InitBinder("pet") void b(WebDataBinder b){ b.setValidator(new PetValidator()); }'
                '@GetMapping("/none") public String n(Owner o){return "";}'
                '@PostMapping("/owner") public String o(@Valid Owner o){return "";}'
                '@PostMapping("/pet") public String p(@Valid Pet p){return "";}')
        r = run({"a/Api": rest(java), "a/Owner": "class Owner {}", "a/Pet": "class Pet {}",
                 "a/PetValidator": "class PetValidator implements Validator {}"})
        self.assertEqual(["None", "@Valid Owner", "@Valid Pet, PetValidator"],
                         [r.row(u)["Validation"] for u in ("/none", "/owner", "/pet")])


class RequestAndResponse(unittest.TestCase):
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
        self.assertEqual(("F", "V", "F", "View: done", "S2"), tuple(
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
            self.assertEqual(want, r.row("/x/list.do")["Command Class"])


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
                              ["URL", "Command Class", "Validation", "Request Object", "Response Object", "Impl Class"]],
                             [[c.value for c in ws[1]] for ws in book])
            self.assertEqual("s", book.worksheets[0]["A2"].data_type)


if __name__ == "__main__":
    unittest.main()
