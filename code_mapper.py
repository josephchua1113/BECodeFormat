# =============================================================================
# CONFIG  -  edit these two lines, then run:  python code_mapper.py
# =============================================================================
REPOSITORY_FOLDER = r"C:\path\to\your\repository"
OUTPUT_FOLDER     = r"C:\path\to\output"
# Keep the r before the quote, and do not end a path with a backslash.

# ----------------------------- Optional settings -----------------------------
# True adds HTTP Method, Controller and Controller Method after the main columns
# of the endpoint tab. Useful when one URL serves both GET and POST.
ADD_CONTROLLER_COLUMNS = False

# True adds an Evidence column to the file tab: why each file got its values.
ADD_EVIDENCE_COLUMN = False

# Folders that are never listed.
EXCLUDED_FOLDERS = {".git", ".svn", ".hg", ".idea", ".vscode", ".settings", ".gradle",
                    ".mvn", "target", "build", "bin", "out", "node_modules", "__pycache__"}

# Test classes are not shown: everything in these folders, and Java files elsewhere
# that import JUnit, TestNG or Mockito. They never count as a mapping either.
TEST_FOLDERS = ("src/test/", "src/it/")

# Classification types, in the order they are grouped in the file tab, with the filename
# endings that identify them. Not case sensitive; a trailing "Impl" is ignored, and the ending
# must be a word of its own (OrderUtil is a Util, Abutil is not). Add endings or types as needed.
CLASSIFICATION_TYPES = {
    "Controller":    ("Controller",),
    "Command":       ("Command", "Cmd", "CommandHandler"),
    "Service":       ("Service",),
    "Processor":     ("Processor",),
    "Builder":       ("Builder",),
    "Mapper":        ("Mapper",),
    "DAO":           ("DAO", "Repository"),
    "Entity":        ("Entity",),
    "DB Schema":     ("Schema",),
    "Data Request":  ("Request", "Req", "ReqDTO"),
    "Data Response": ("Response", "Resp", "RespDTO"),
    "Error Response": (),
    "Error":         ("Error",),
    "Util":          ("Util", "Utils", "Utility", "Utilities"),
    "Config":        ("Config", "Configuration", "Configurer"),
}
# Words that classify a Java file wherever they are in the name: TokenRequestBody is a Data Request.
# With several of them the first in this list wins.
CLASSIFICATION_WORDS = {"Error": ("Error",), "Data Request": ("Request",), "Data Response": ("Response",)}

# Words that together make a type of their own: ErrorResponse and ErrorService are Error Response.
# An ErrorService that a command imports still shows in the Service Class column.
CLASSIFICATION_WORD_PAIRS = {"Error Response": (("Error", "Response"), ("Error", "Service"))}

# A Java file is an Entity when it is in one of these folders or its name starts with one of these.
ENTITY_FOLDERS  = ("entity", "entities")
ENTITY_PREFIXES = ("tpib",)

# True: an ending of another type wins over the words and entity rules above, so RequestMapper is
# a Mapper, ErrorMapper a Mapper and TpibUserRepository a DAO. False: the words and entity rules win.
ENDING_WINS = True

# Entity Function and Application Logging columns: the functions of a command class where reading
# starts, and the logging functions whose calls are listed.
PROCESS_FUNCTIONS = ("process",)
LOGGING_FUNCTIONS = ("performApplicationLogging",)

# Response wrappers that are peeled off: ApiSingleResponse<DataResponse> is shown as DataResponse.
# The script prints other wrappers it meets, so you can add them here.
RESPONSE_WRAPPERS = ("ApiSingleResponse",)

# Methods that fetch a bean by its name, such as getBean("x") or getService(X.BEAN_ID).
BEAN_LOOKUPS = ("getBean", "getService")

CONFIG_EXTENSIONS    = {".xml", ".properties", ".yml", ".yaml", ".toml", ".ini", ".conf", ".cfg",
                        ".gradle", ".env"}
DB_SCHEMA_EXTENSIONS = {".sql", ".ddl"}
# =============================================================================
"""
Maps a legacy Java / Spring MVC repository to an Excel workbook.

Tab "File Summary"      every file, its classification, and its mapping status
Tab "Endpoint Mapping"  one row per endpoint URL found in the controllers

Nothing in the endpoint tab or the mapping status is guessed. Whatever the code does not
settle is written as Undetermined, with the candidates in brackets where there are any.

Classification, in this order. It stays blank when none applies.
  1. Java files marked @Entity, @Embeddable or @MappedSuperclass are Entity
  2. The filename ends with one of the CLASSIFICATION_TYPES endings above
  3. Java files in an entity folder, or with an entity prefix, are Entity
  4. Java files with Error, Request or Response anywhere in the name. Error together with
     Response or Service is Error Response, and ErrorService is so despite its ending
  5. The file type: .sql is DB Schema; .properties, .yml and known XML formats are Config
  6. The code: annotations such as @RestController, @Service, @Repository or @Configuration,
     database access, or use by an endpoint as its request or response object

Command Class, Validation, Service Class and Impl Class
  Command Class  the command value of @CommandHandler(command = ..., validator = ...)
  Validation     the validator value of the same @CommandHandler
  Service Class  every service of the file tab that the command class file imports, or names in
                 its code (same package, wildcard import or full name need no import line). An
                 imported service counts even when it is not used. Parent classes of the command
                 are read too. When @CommandHandler is on one method, only that method counts.
                 The command class is the one named by the command value, the class that carries
                 the @CommandHandler, or a Command class that the endpoint uses. An imported
                 ...Service class that is not in the repository is listed as well
  Impl Class     the implementations the endpoint calls, and those behind the Service Class
  An endpoint gets the @CommandHandler that is on its own method or controller, on the
  implementation it calls, or whose command or request type it uses. A value is shown
  without quotes, .class or surrounding < >.

Entity Function and Application Logging
  Entity Function      the code lines that name a type the file tab classifies as Entity, use a
                       variable of such a type, or call a function that returns one
  Application Logging  the code lines that call performApplicationLogging
  Both read the process function of the command class (or the method that carries the
  @CommandHandler), the functions of the same class that it calls, and the service functions
  that it calls directly. A service that is called by another service is not read.
  Each entry is the whole statement, on one line and without comments, one entry per line in
  the cell. When a service has several possible implementations they are named as Undetermined.

Mapping status
  Mapped         a chain of references in the code links an endpoint to the file.
                 A config file is mapped when it wires, or gives a property to, a mapped class
  Undetermined   it is one of several candidates and the code does not say which one is used
  Unmapped       no endpoint refers to it, directly or indirectly. This does NOT prove dead
                 code: schedulers, listeners, filters and reflection run without a controller

Endpoints are read from @RequestMapping / @GetMapping / ... annotations and from
old Spring XML (SimpleUrlHandlerMapping and beans named "/something").
URLs do not include the servlet context path or the DispatcherServlet pattern.

This is static text analysis: the repository is only read, never run or changed.
Requires Python 3.8+ and openpyxl  (pip install openpyxl)
"""
import os
import re
import sys
import xml.etree.ElementTree as ET
from bisect import bisect_right
from collections import defaultdict
from datetime import datetime
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("openpyxl is missing. Install it with:  pip install openpyxl")

HTTP_ANNOTATIONS = {"RequestMapping": "", "GetMapping": "GET", "PostMapping": "POST",
                    "PutMapping": "PUT", "DeleteMapping": "DELETE", "PatchMapping": "PATCH"}
BEAN_ANNOTATIONS = {"Service", "Component", "Repository", "Controller", "RestController", "Named"}
# Containers that are peeled off to reach the real request / response object.
WRAPPERS = {"ResponseEntity", "HttpEntity", "RequestEntity", "Mono", "CompletableFuture", "Future",
            "Callable", "DeferredResult", "WebAsyncTask", "ListenableFuture", "CompletionStage", "Optional"} | set(RESPONSE_WRAPPERS)
OPAQUE = {"", "?", "Object"} | WRAPPERS
VIEW_TYPES = {"ModelAndView", "View", "RedirectView"}
LEGACY_HANDLERS = {"handle", "handleRequest", "handleRequestInternal", "onSubmit", "doSubmitAction",
                   "formBackingObject", "referenceData", "processFormSubmission", "showForm",
                   "processFinish", "processCancel", "onBindAndValidate"}
CONTAINERS = {"List", "Set", "Collection", "Map", "Iterable", "ObjectProvider"}
DATABASE_APIS = {"JdbcTemplate", "NamedParameterJdbcTemplate", "JdbcOperations", "SimpleJdbcTemplate",
                 "SimpleJdbcCall", "SimpleJdbcInsert", "JdbcClient", "EntityManager", "SessionFactory",
                 "HibernateTemplate", "SqlSession", "SqlSessionTemplate", "SqlMapClient",
                 "SqlMapClientTemplate", "MongoTemplate"}
CONFIG_XML_ROOTS = {"beans", "web-app", "project", "configuration", "persistence", "entity-mappings",
                    "hibernate-configuration", "hibernate-mapping", "sqlMapConfig", "ehcache", "faces-config",
                    "Configuration", "struts", "struts-config", "tiles-definitions", "ivy-module", "settings", "Context"}
NO_VALUE = "None"
UNKNOWN = "Undetermined"
warnings = []


# ------------------------------- Text helpers --------------------------------
def read_text(path):
    data = path.read_bytes()
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            pass
    return data.decode("latin-1")


JAVA_TOKEN = re.compile(r'"""[\s\S]*?"""|"(?:\\.|[^"\\\n])*"|\'(?:\\.|[^\'\\\n])*\'|//[^\n]*|/\*[\s\S]*?\*/')


def blank(text):
    return re.sub(r"[^\n]", " ", text)


def strip_java(src):
    """Return (code without comments, code without comments and string contents); offsets are kept."""
    clean = JAVA_TOKEN.sub(lambda m: blank(m[0]) if m[0][0] == "/" else m[0], src)
    masked = JAVA_TOKEN.sub(lambda m: blank(m[0]) if m[0][0] == "/"
                            else m[0][0] + blank(m[0][1:-1]) + m[0][-1], src)
    return clean, masked


def match_brackets(masked):
    pairs, stack = {}, []
    for m in re.finditer(r"[(){}]", masked):
        if m[0] in "({":
            stack.append((m[0], m.start()))
        else:
            want = "(" if m[0] == ")" else "{"
            while stack:
                kind, pos = stack.pop()
                if kind == want:
                    pairs[pos] = m.start()
                    break
    return pairs


def split_top(text, separator=","):
    """Split on a separator that is outside brackets, generics and strings."""
    parts, depth, start = [], 0, 0
    masked = JAVA_TOKEN.sub(lambda m: "_" * len(m[0]), text)
    for i, ch in enumerate(masked):
        if ch in "([{<":
            depth += 1
        elif ch in ")]}" or (ch == ">" and masked[i - 1:i] != "-"):
            depth = max(0, depth - 1)
        elif ch == separator and depth == 0:
            parts.append(text[start:i])
            start = i + 1
    parts.append(text[start:])
    return [p.strip() for p in parts if p.strip()]


def drop_leading_generics(text):
    text = text.strip()
    if text.startswith("<"):
        depth = 0
        for i, ch in enumerate(text):
            depth += (ch == "<") - (ch == ">")
            if depth == 0:
                return text[i + 1:].strip()
    return text


def base_name(type_text):
    return re.split(r"[<\[\s]", type_text.strip(), maxsplit=1)[0]


def type_args(type_text):
    m = re.match(r"[\w.]+\s*<(.*)>\s*$", type_text.strip(), re.S)
    return split_top(m[1]) if m else []


def short_type(type_text):
    text = re.sub(r"\b(?:[a-z_]\w*\.)+(?=[A-Z])", "", type_text)
    return re.sub(r"\s*,\s*", ", ", re.sub(r"\s+", " ", text)).strip()


def type_from_name(filename):
    """Classification type whose ending is the last word of the filename, or ''."""
    stem = re.sub(r"(?<=\w)Impl$", "", filename.rsplit(".", 1)[0])
    for label, endings in CLASSIFICATION_TYPES.items():
        for ending in sorted(endings, key=len, reverse=True):
            start = len(stem) - len(ending)
            if start >= 0 and stem.lower().endswith(ending.lower()) and (
                    start == 0 or stem[start].isupper() or not stem[start - 1].isalpha()):
                return label
    return ""


def has_word(filename, word):
    """True when the word is anywhere in the filename: ErrorCode and Errors have Error, Errorless has not."""
    stem = filename.rsplit(".", 1)[0]
    for m in re.finditer(re.escape(word), stem, re.I):
        starts = m.start() == 0 or stem[m.start()].isupper() or not stem[m.start() - 1].isalpha()
        if starts and re.match(r"s?(?![a-z])", stem[m.end():]):
            return True
    return False


def type_from_word(filename):
    """Classification type of a word anywhere in the filename, or ''."""
    return next((label for label, words in CLASSIFICATION_WORDS.items() if any(has_word(filename, w) for w in words)), "")


def type_from_pair(filename, ending=""):
    """Type of a pair of words in the filename, or ''. With an ending, only pairs that contain that ending."""
    for label, pairs in CLASSIFICATION_WORD_PAIRS.items():
        for pair in pairs:
            if all(has_word(filename, w) for w in pair) and (not ending or ending in map(type_from_name, pair)):
                return label
    return ""


def java_type(rel, main_type):
    """(classification or '', evidence) of a Java file by its name, folder and entity annotations."""
    folder, _, name = rel.rpartition("/")
    if main_type and main_type.annotation("Entity", "Embeddable", "MappedSuperclass"):
        return "Entity", "entity annotation"
    ending = type_from_name(name)
    strong = bool(ending) and ending not in CLASSIFICATION_WORDS
    if strong and ENDING_WINS:
        pair = type_from_pair(name, ending)
        return (pair, "words in the filename") if pair else (ending, "filename ending")
    if {part.lower() for part in folder.split("/")} & {f.lower() for f in ENTITY_FOLDERS}:
        return "Entity", "entity folder"
    if name.lower().startswith(tuple(p.lower() for p in ENTITY_PREFIXES)):
        return "Entity", "entity prefix"
    word = type_from_pair(name) or type_from_word(name)
    if word:
        return word, "word in the filename"
    return ending, "filename ending"


def one_line(code):
    """Code that spans several source lines, on one line; strings are left as they are."""
    def join(m):
        if not m[0].isspace():
            return m[0]
        glued = "\n" in m[0] and (code[:m.start()].endswith("(") or code[m.end():m.end() + 1] in (".", ")"))
        return "" if glued else " "
    return re.sub(JAVA_TOKEN.pattern + r"|\s+", join, code).strip()


def undetermined(detail):
    return f"{UNKNOWN} ({detail})"


def simple(type_text):
    """Last part of a type name, without package, generics or array."""
    return base_name(type_text).split(".")[-1]


def is_opaque(type_text):
    """True for a type that says nothing: ?, Object, a raw wrapper, a type variable such as T."""
    return simple(type_text) in OPAQUE or bool(re.fullmatch(r"[A-Z]\d?", simple(type_text)))


def unique(items):
    return list(dict.fromkeys(i for i in items if i))


def ends_with(name, endings):
    return name.lower().endswith(tuple(e.lower() for e in endings))


# ------------------------------- Java parsing --------------------------------
class Annotation:
    def __init__(self, name, args):
        self.name, self.values = name.split(".")[-1], {}
        for part in split_top(args):
            m = re.match(r"(\w+)\s*=(?!=)\s*([\s\S]*)", part)
            self.values[m[1] if m else "value"] = (m[2] if m else part).strip()


class Param:
    def __init__(self, type_text, name, annotations):
        self.type, self.name, self.annotations, self.varargs = type_text, name, annotations, False


class Method:
    def __init__(self, owner, name, returns, params, annotations, span, modifiers):
        self.owner, self.name, self.returns, self.params = owner, name, returns, params
        self.annotations, self.span, self.modifiers = annotations, span, modifiers


class Field:
    def __init__(self, type_text, name, init, annotations):
        self.type, self.name, self.init, self.annotations = type_text, name, init, annotations


class JavaType:
    def __init__(self, file, name, kind, outer):
        self.file, self.name, self.kind, self.outer = file, name, kind, outer
        self.annotations, self.supers, self.abstract = [], [], kind in ("interface", "@interface")
        self.fields, self.methods, self.constructors = {}, [], []
        self.fqn = f"{outer.fqn}.{name}" if outer else ".".join(filter(None, (file.package, name)))

    def annotation(self, *names):
        return next((a for a in self.annotations if a.name in names), None)


MODIFIERS = (r"(?:(?:public|private|protected|static|final|abstract|synchronized|native|default|"
             r"strictfp|transient|volatile|sealed|non-sealed)\s+)*")
TYPE_DECL = re.compile(r"^\s*(" + MODIFIERS + r")(class|interface|enum|record|@\s*interface)\s+(\w+)")


class JavaFile:
    def __init__(self, path, rel):
        self.path, self.rel = path, rel
        self.clean, self.masked = strip_java(read_text(path))
        self.pairs, self._openers = match_brackets(self.masked), None
        m = re.search(r"^\s*package\s+([\w.]+)\s*;", self.masked, re.M)
        self.package = m[1] if m else ""
        self.imports, self.wildcards, self.static_imports = {}, [], {}
        last = m.end() if m else 0
        for m in re.finditer(r"^\s*import\s+(static\s+)?([\w.]+?)(\.\*)?\s*;", self.masked, re.M):
            last = m.end()
            if m[1]:
                if not m[3]:
                    self.static_imports[m[2].rsplit(".", 1)[-1]] = m[2]
            elif m[3]:
                self.wildcards.append(m[2])
            else:
                self.imports[m[2].rsplit(".", 1)[-1]] = m[2]
        self.code_start = last
        self.types = []
        self._members(last, len(self.masked), None)

    def annotations(self, start, end):
        """Return the annotations in a range, plus the range with the annotations blanked out."""
        found, text, pos = [], self.masked[start:end], start
        pattern = re.compile(r"@(?!\s*interface\b)\s*([\w.]+)")
        while True:
            m = pattern.search(self.masked, pos, end)
            if not m:
                return found, text
            stop, args = m.end(), ""
            bracket = re.compile(r"\s*\(").match(self.masked, stop, end)
            if bracket and bracket.end() - 1 in self.pairs:
                stop = self.pairs[bracket.end() - 1] + 1
                args = self.clean[bracket.end():stop - 1]
            found.append(Annotation(m[1], args))
            text = text[:m.start() - start] + " " * (stop - m.start()) + text[stop - start:]
            pos = stop

    def openers(self):
        """Closing bracket position -> opening bracket position."""
        if self._openers is None:
            self._openers = {close: start for start, close in self.pairs.items()}
        return self._openers

    def _members(self, start, end, owner):
        begin, pos, assigned = start, start, False
        token = re.compile(r"[({;=]")
        while True:
            m = token.search(self.masked, pos, end)
            if not m:
                return
            at, ch = m.start(), m[0]
            pos = at + 1
            if ch == "=":
                assigned = True
            elif ch == "(" or (ch == "{" and assigned):
                pos = self.pairs.get(at, at) + 1
            else:
                close = self.pairs.get(at, end) if ch == "{" else None
                self._member(begin, at, close, owner)
                pos = begin = (close + 1) if ch == "{" else at + 1
                assigned = False

    def _member(self, start, end, close, owner):
        annotations, header = self.annotations(start, end)
        decl = TYPE_DECL.match(header)
        if decl:
            if close is not None:
                self._type(decl, header, annotations, end, close, owner)
            return
        if owner is None or not header.strip():
            return
        paren, equals = header.find("("), header.find("=")
        if paren >= 0 and (equals < 0 or paren < equals):
            self._method(header, paren, start, end, close, annotations, owner)
        elif close is None:
            m = re.match(r"\s*(" + MODIFIERS + r")([\w.$]+(?:\s*<[^=;]*>)?(?:\s*\[\s*\])*)\s+(\w+)", header)
            if m:
                init = self.clean[start + equals + 1:end].strip() if equals >= 0 else ""
                owner.fields[m[3]] = Field(m[2], m[3], init, annotations)
                for extra in split_top(header[m.end():])[1:] if equals < 0 else []:
                    owner.fields[extra] = Field(m[2], extra, "", annotations)

    def _type(self, decl, header, annotations, body, close, owner):
        kind = re.sub(r"\s", "", decl[2])
        t = JavaType(self, decl[3], kind, owner)
        t.annotations = annotations
        t.abstract = t.abstract or "abstract" in decl[1]
        rest = drop_leading_generics(header[decl.end():])
        rest = re.sub(r"^\([\s\S]*?\)", "", rest)
        for m in re.finditer(r"\b(?:extends|implements)\b([\s\S]*?)(?=\bextends\b|\bimplements\b|\bpermits\b|$)", rest):
            t.supers += split_top(m[1])
        self.types.append(t)
        self._members(body + 1, close, t)

    def _method(self, header, paren, start, end, close, annotations, owner):
        head = re.match(r"\s*(" + MODIFIERS + r")([\s\S]*)$", header[:paren])
        m = re.match(r"(?:([\s\S]+?)\s+)?(\w+)\s*$", drop_leading_generics(head[2]))
        if not m or start + paren not in self.pairs:
            return
        params, open_at = [], start + paren
        inner_end = self.pairs[open_at]
        pos = open_at + 1
        for raw in split_top(self.clean[pos:inner_end]):
            at = self.clean.index(raw, pos, inner_end)
            pos = at + len(raw)
            notes, text = self.annotations(at, pos)
            p = re.match(r"\s*(?:final\s+)?([\s\S]+?)(?:\s*\.\.\.)?\s*\b(\w+)\s*(?:\[\s*\])*\s*$", text)
            if p:
                params.append(Param(p[1].strip(), p[2], notes))
                params[-1].varargs = "..." in text
        span = (end + 1, close) if close is not None else None
        method = Method(owner, m[2], (m[1] or "").strip(), params, annotations, span, head[1])
        (owner.methods if m[1] else owner.constructors).append(method)


# -------------------------------- Spring XML ---------------------------------
class Bean:
    def __init__(self, names, cls, parent, file):
        self.names, self.cls, self.parent, self.file = names, cls, parent, file
        self.values, self.refs, self.maps = {}, defaultdict(list), []


def local(tag):
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def parse_bean(el, rel, beans):
    names = [n for n in re.split(r"[,;\s]+", f"{el.get('id', '')} {el.get('name', '')}") if n]
    bean = Bean(names, el.get("class", ""), el.get("parent"), rel)
    beans.append(bean)
    for key, value in el.attrib.items():                       # p:commandClass="..." shortcuts
        if key.startswith("{http://www.springframework.org/schema/p}"):
            key = local(key)
            if key.endswith("-ref"):
                bean.refs[key[:-4]].append(value)
            else:
                bean.values[key] = value
    for child in el:
        if local(child.tag) not in ("property", "constructor-arg"):
            continue
        name = child.get("name", "")
        if child.get("value") is not None:
            bean.values[name] = child.get("value").strip()
        if child.get("ref"):
            bean.refs[name].append(child.get("ref"))
        stack = list(child)
        while stack:
            node = stack.pop(0)
            tag = local(node.tag)
            text = (node.text or "").strip()
            if tag == "bean":                                   # inner bean
                bean.refs[name].append(parse_bean(node, rel, beans))
                continue
            if tag == "ref":
                bean.refs[name].append(node.get("bean") or node.get("local") or "")
            elif tag == "value" and text:
                bean.values.setdefault(name, text)
                if name in ("mappings", "urlMap"):
                    for line in text.splitlines():
                        if "=" in line:
                            bean.maps.append(tuple(s.strip() for s in line.split("=", 1)))
            elif tag == "prop":
                bean.maps.append((node.get("key", ""), text))
            elif tag == "entry" and node.get("key"):
                ref = node.get("value-ref") or node.get("value")
                inner = next((c for c in node if local(c.tag) in ("ref", "value")), None)
                if ref is None and inner is not None:
                    ref = inner.get("bean") or inner.get("local") or (inner.text or "").strip()
                if ref:
                    bean.maps.append((node.get("key"), ref))
                    if node.get("value-ref") or (inner is not None and local(inner.tag) == "ref"):
                        bean.refs[name].append(ref)
                continue
            stack = list(node) + stack
    return bean


# --------------------------------- Analyzer ----------------------------------
class Repository:
    def __init__(self, root, skip):
        self.root = root
        self.files = []                                        # relative paths, "/" separated
        self.java, self.xml_text, self.beans = {}, {}, []
        self.xml_root, self.properties = {}, {}
        self.ambiguous = set()                                 # classes that a lookup could not choose between
        for folder, dirs, names in os.walk(root):
            dirs[:] = sorted(d for d in dirs if d not in EXCLUDED_FOLDERS
                             and (Path(folder) / d).resolve() != skip)
            for name in sorted(names):
                self.files.append((Path(folder) / name).relative_to(root).as_posix())
        for rel in self.files:
            try:
                self._load(rel)
            except (OSError, RecursionError) as error:
                warnings.append(f"Could not read {rel}: {error}")
        self._index()

    def is_test(self, rel):
        if any(f"/{folder}" in f"/{rel}" for folder in TEST_FOLDERS):
            return True
        file = self.java.get(rel)
        return bool(file) and bool(re.search(
            r"^\s*import\s+(?:static\s+)?(?:org\.junit|junit\.framework|org\.testng|org\.mockito)\b", file.masked, re.M))

    def _load(self, rel):
        path, low = self.root / rel, rel.lower()
        if low.endswith(".java"):
            self.java[rel] = JavaFile(path, rel)
        elif low.endswith((".properties", ".yml", ".yaml")):
            if not self.is_test(rel):
                self.properties[rel] = read_properties(path)
        elif low.endswith(".xml"):
            text = read_text(path)
            self.xml_text[rel] = re.sub(r"<!--[\s\S]*?-->", "", text)
            try:
                tree = ET.fromstring(path.read_bytes())
            except (ET.ParseError, ValueError, LookupError) as error:
                warnings.append(f"Could not parse XML {rel}: {error}")
                return
            self.xml_root[rel] = local(tree.tag)
            if self.is_test(rel) or not re.search(r"<(?:\w+:)?beans\b", text):
                return
            containers = [tree] + [e for e in tree.iter() if local(e.tag) == "beans" and e is not tree]
            for container in containers:
                for el in container:
                    if local(el.tag) == "bean":
                        parse_bean(el, rel, self.beans)

    def _index(self):
        self.by_fqn, self.subtypes = defaultdict(list), defaultdict(list)
        self.types = [t for f in self.java.values() if not self.is_test(f.rel) for t in f.types]
        for t in self.types:
            self.by_fqn[t.fqn].append(t)
        for t in self.types:
            for parent in self.parents(t):
                self.subtypes[parent].append(t)
        self.sql_maps = {n for text in self.xml_text.values() for n in re.findall(r'<mapper\s+namespace\s*=\s*"([^"]+)"', text)}
        self._index_beans()
        # the services of the file tab: by filename, else by @Service
        self.services = set()
        for file in self.java.values():
            if file.types and not self.is_test(file.rel):
                name = file.rel.rsplit("/", 1)[-1]
                main_type = next((t for t in file.types if t.name == name[:-5]), file.types[0])
                named = java_type(file.rel, main_type)[0]
                if named == "Service" or (named in CLASSIFICATION_WORD_PAIRS and type_from_name(name) == "Service") or (not named and main_type.annotation("Service")
                                          and not self.annotated(main_type, "Controller", "RestController")):
                    self.services.add(main_type)

    def _index_beans(self):
        """Bean name -> definition. A name with two different definitions is not used at all."""
        definitions, targets = defaultdict(list), defaultdict(list)
        for bean in self.beans:
            for name in bean.names:
                definitions[name].append(bean)
        content = lambda b: (b.cls, b.parent, b.values, dict(b.refs), b.maps)
        clash = {n for n, found in definitions.items() if any(content(b) != content(found[0]) for b in found)}
        self.bean_by_name = {n: found[0] for n, found in definitions.items() if n not in clash}
        self.bean_type, self.primary, self.java_beans, self.opaque_beans = {}, set(), set(), []
        for t in self.types:
            note = t.annotation(*BEAN_ANNOTATIONS)
            if note:
                name = self.strings(note.values.get("value", ""), t)
                default = t.name if t.name[:1].isupper() and t.name[1:2].isupper() else t.name[0].lower() + t.name[1:]
                targets[name[0] if name and name[0] else default].append(t)
                self.java_beans.add(t)
            if t.annotation("Primary"):
                self.primary.add(t)
            for method in t.methods:
                note = next((a for a in method.annotations if a.name == "Bean"), None)
                if not note or not method.span:
                    continue
                body = t.file.masked[slice(*method.span)]
                made = unique(re.findall(r"\breturn\s+new\s+([\w.]+)", body))
                target = self.resolve(made[0], t) if len(made) == 1 and body.count("return") == 1 else None
                names = self.strings(note.values.get("value") or note.values.get("name") or "", t) or [method.name]
                if target:
                    self.java_beans.add(target)
                    if any(a.name == "Primary" for a in method.annotations):
                        self.primary.add(target)
                else:
                    declared = self.resolve(method.returns, t)
                    if declared:
                        self.opaque_beans.append(declared)
                for name in names:
                    targets[name].append(target)
        self.xml_beans_of = defaultdict(list)
        for bean in self.beans:
            target = self.type_of_bean(bean)
            if target:
                self.xml_beans_of[target].append(bean)
            for name in bean.names:
                if name not in clash:
                    targets[name].append(target)
        for name, found in targets.items():
            if len(set(found)) > 1:
                clash.add(name)
            elif found[0]:
                self.bean_type[name] = found[0]
        for name in clash:
            self.bean_type.pop(name, None)
            self.bean_by_name.pop(name, None)
            warnings.append(f"Bean name '{name}' has more than one definition, so references to it are Undetermined")

    def is_bean(self, t):
        return t in self.java_beans or t in self.xml_beans_of

    # ---- name resolution
    @staticmethod
    def source_root(file):
        tail = f"{file.package.replace('.', '/')}/" if file.package else ""
        folder = file.rel[:len(file.rel) - len(file.rel.rsplit("/", 1)[-1])]
        return folder[:len(folder) - len(tail)] if folder.endswith(tail) else folder

    def pick(self, fqn, file):
        """The class with this full name. With several copies, only the one in the same module counts."""
        found = self.by_fqn.get(fqn, [])
        if len(found) < 2:
            return found[0] if found else None
        near = [t for t in found if file and self.source_root(t.file) == self.source_root(file)]
        if len(near) == 1:
            return near[0]
        self.ambiguous.update(found)
        warnings.append(f"Class {fqn} exists {len(found)} times, so references from other modules are Undetermined")
        return None

    def resolve(self, name, ctx):
        """Find the repository type that a name refers to, following Java's import rules."""
        name = base_name(name).replace("$", ".")
        if not name:
            return None
        file = ctx.file if isinstance(ctx, JavaType) else ctx
        head, _, tail = name.partition(".")
        if tail and not head[0].isupper():
            return self.pick(name, file)
        found = None
        scope = ctx if isinstance(ctx, JavaType) else None
        while scope and not found:
            found = self.pick(f"{scope.fqn}.{head}", file)
            scope = scope.outer
        if not found:
            found = next((t for t in file.types if t.name == head and t in self.by_fqn.get(t.fqn, ())), None)
        if not found and head in file.imports:
            found = self.pick(file.imports[head], file)
            if not found:
                return None
        for package in [file.package] + file.wildcards:
            found = found or self.pick(".".join(filter(None, (package, head))), file)
        return self.pick(f"{found.fqn}.{tail}", file) if found and tail else found

    def parents(self, t):
        return unique(self.resolve(s, t) for s in t.supers)

    def lineage(self, t):
        """The type, then its repository supertypes, nearest first."""
        seen, queue = [], [t]
        while queue:
            current = queue.pop(0)
            if current not in seen:
                seen.append(current)
                queue += self.parents(current)
        return seen

    def super_names(self, t):
        return {base_name(s).split(".")[-1] for p in self.lineage(t) for s in p.supers}

    def strings(self, expr, ctx, depth=0):
        """Evaluate a String expression or {array}, following constants."""
        expr = expr.strip()
        if not expr or depth > 8:
            return []
        if expr.startswith("{") and expr.endswith("}"):
            return [s for part in split_top(expr[1:-1]) for s in self.strings(part, ctx, depth + 1)]
        out = ""
        for part in split_top(expr, "+"):
            literal = re.fullmatch(r'"((?:\\.|[^"\\])*)"', part)
            if literal:
                out += re.sub(r"\\(.)", r"\1", literal[1])
                continue
            owner, _, constant = part.rpartition(".")
            types = [self.resolve(owner, ctx)] if owner else (
                [p for p in self.lineage(ctx)] + ([ctx.outer] if ctx.outer else []))
            if not owner and constant in ctx.file.static_imports:
                types.append(self.pick(ctx.file.static_imports[constant].rpartition(".")[0], ctx.file))
            field = next(((t, t.fields[constant]) for t in types if t and constant in t.fields), None)
            value = self.strings(field[1].init, field[0], depth + 1) if field else []
            out += value[0] if value else f"<{part}>"
        return [out]

    # ---- beans and implementations
    def type_of_bean(self, bean, depth=0):
        if not isinstance(bean, Bean):
            bean_name, bean = bean, self.bean_by_name.get(bean)
            if bean is None:
                return self.bean_type.get(bean_name)
        if depth > 5:
            return None
        found = self.pick(bean.cls.strip().replace("$", "."), None) if bean.cls else None
        if found:
            return found
        for target in bean.refs.get("target", []) + ([bean.parent] if bean.parent and not bean.cls else []):
            found = self.type_of_bean(target, depth + 1)       # transaction proxies, parent beans
            if found:
                return found
        return None

    def looked_up(self, file, ctx, span=None):
        """(class or None, expression) for each lookup by bean name: getBean("x"), getService(X.BEAN_ID)."""
        found = []
        pattern = re.compile(rf'\b(?:{"|".join(BEAN_LOOKUPS)})\s*\(\s*("[^"\n]*"|[\w.]+)\s*[,)]')
        for m in pattern.finditer(file.clean, *(span or (file.code_start,))):
            if not re.search(r"\.\s*class$", m[1]):
                names = self.strings(m[1], ctx)
                found.append((self.type_of_bean(names[0]) if names else None, m[1]))
        return found

    def bean_property(self, bean, name, depth=0):
        """Return (plain value, [referenced beans]), looking at parent beans too."""
        if name in bean.values or name in bean.refs:
            return bean.values.get(name), bean.refs.get(name, [])
        parent = self.bean_by_name.get(bean.parent) if bean.parent and depth < 5 else None
        return self.bean_property(parent, name, depth + 1) if parent else (None, [])

    def concrete(self, t):
        found, queue, seen = [], [t], set()
        while queue:
            current = queue.pop(0)
            if current in seen:
                continue
            seen.add(current)
            if not current.abstract:
                found.append(current)
            queue += self.subtypes[current]
        return found

    def made_by_code(self, field, ctx):
        """Classes assigned with 'new' at the declaration or in a constructor."""
        made = re.findall(r"^new\s+([\w.]+)", field.init)
        for c in ctx.constructors:
            if c.span:
                made += re.findall(rf"(?<![\w.])(?:this\s*\.\s*)?{re.escape(field.name)}\s*=\s*new\s+([\w.]+)",
                                   ctx.file.masked[slice(*c.span)])
        return unique(self.resolve(m, ctx) for m in made)

    def implementations(self, declared, field, ctx):
        """Classes that can be behind a field, narrowed by the rules Spring itself applies.

        One result: settled. Several: the code does not say which. None: nothing found.
        """
        made = self.made_by_code(field, ctx)
        if made:
            return made
        wired, references = [], 0
        for bean in self.xml_beans_of.get(ctx, []):
            for ref in self.bean_property(bean, field.name)[1]:
                references += 1
                wired.append(self.type_of_bean(ref))
        if references:
            return unique(wired) if all(wired) else self.concrete(declared) if len(self.concrete(declared)) > 1 else []
        options = self.concrete(declared)
        notes = list(field.annotations)
        for method in ctx.constructors + ctx.methods:
            for p in method.params:
                if p.type == field.type and (p.name == field.name or len(method.params) == 1):
                    notes += p.annotations + (method.annotations if method in ctx.methods else [])
        for note in notes:
            if note.name in ("Qualifier", "Resource", "Named"):
                name = self.strings(note.values.get("name") or note.values.get("value") or "", ctx)
                if name and name[0]:
                    target = self.bean_type.get(name[0])
                    return [target] if target in options else options if len(options) > 1 else []
        if len(options) < 2 or not any(self.is_bean(t) for t in self.concrete(ctx)):
            return options                                     # Spring's rules only hold inside a bean
        if any(b in self.lineage(declared) or declared in self.lineage(b) for b in self.opaque_beans):
            return options                                     # an @Bean method hides what it returns
        primary = [t for t in options if t in self.primary]
        if len(primary) == 1:
            return primary
        registered = [t for t in options if self.is_bean(t)]
        if not primary and self.bean_type.get(field.name) in registered:
            return [self.bean_type[field.name]]
        return registered or options

    def injected_group(self, field, ctx):
        """List<Service>, Map<String, Service>...: Spring injects every matching bean."""
        found = []
        if simple(field.type) in CONTAINERS and not field.init:
            for name in type_args(field.type):
                declared = self.resolve(name, ctx)
                found += [t for t in self.concrete(declared) if self.is_bean(t)] if declared else []
        return found

    def annotated(self, t, *names):
        """Annotation on the class itself, or inside one of the repository's own annotations."""
        for note in t.annotations:
            custom = self.resolve(note.name, t)
            if note.name in names or (custom and custom.kind == "@interface" and custom.annotation(*names)):
                return True
        return False

    def dao_evidence(self, t, depth=0):
        """Why a class is a DAO, or ''."""
        if t.annotation("Repository"):
            return "@Repository"
        if t.annotation("Mapper") and ("org.apache.ibatis" in t.file.imports.get("Mapper", "")
                                       or "org.apache.ibatis.annotations" in t.file.wildcards):
            return "MyBatis @Mapper"
        if t.fqn in self.sql_maps:
            return "MyBatis map"
        for p in self.lineage(t):
            for name in p.supers:
                if simple(name) == "Repository" and p.file.imports.get("Repository") == "org.springframework.data.repository.Repository":
                    return "extends Spring Data Repository"
                if re.fullmatch(r"(?:Jpa|Crud|ListCrud|PagingAndSorting|Mongo)Repository|"
                                r"(?:Jdbc|NamedParameterJdbc|Hibernate|SqlMapClient|SqlSession|Jpa)DaoSupport", simple(name)):
                    return f"extends {simple(name)}"
        if not t.annotation("Service", "Controller", "RestController", "Configuration"):
            for f in t.fields.values():
                if simple(f.type) in DATABASE_APIS and not self.resolve(f.type, t):
                    return f"uses {simple(f.type)}"
        options = [o for o in self.concrete(t) if o is not t] if t.kind == "interface" and depth < 3 else []
        if options and all(self.dao_evidence(o, depth + 1) for o in options):
            return "implemented only by DAOs"
        return ""

    def field_of(self, t, name):
        for owner in self.lineage(t):
            if name in owner.fields:
                return owner, owner.fields[name]
        return None, None


class Endpoint:
    def __init__(self, url, http, controller, handler):
        self.url, self.http, self.controller, self.handler = url, http, controller, handler
        self.command, self.validation, self.request, self.response, self.impl = [], [], [], [], []
        self.services, self.entity_lines, self.logging_lines = [], [], []
        self.request_types, self.response_types, self.views, self.handlers = [], [], [], []


class Mapper:
    def __init__(self, repo):
        self.repo = repo
        self.endpoints = []
        self.legacy_controllers = set()
        self.without_process, self._local_cache = [], {}
        self.command_handlers, self.linked = self._command_handlers(), set()
        self._annotated_endpoints()
        self._xml_endpoints()
        loose = [t.name for note, t, _ in self.command_handlers if id(note) not in self.linked]
        if loose:
            warnings.append(f"{len(loose)} of {len(self.command_handlers)} @CommandHandler annotations could not be "
                            f"linked to an endpoint: {', '.join(unique(loose)[:10])}{' ...' if len(unique(loose)) > 10 else ''}")

    # ---- finding endpoints
    @staticmethod
    def join(prefix, path):
        return "/" + "/".join(p for p in (prefix.strip("/"), path.lstrip("/")) if p)

    def mapping(self, annotations, ctx):
        """Return (paths, HTTP methods) of the mapping annotation, or None."""
        for note in annotations:
            if note.name in HTTP_ANNOTATIONS:
                paths = self.repo.strings(note.values.get("value") or note.values.get("path") or "", ctx)
                verbs = HTTP_ANNOTATIONS[note.name] or ", ".join(
                    re.findall(r"\b(GET|POST|PUT|DELETE|PATCH|HEAD|OPTIONS)\b", note.values.get("method", "")))
                return paths or [""], verbs
        return None

    def _annotated_endpoints(self):
        repo = self.repo
        for t in repo.types:
            if t.abstract or t.kind != "class":
                continue
            line = repo.lineage(t)
            if not any(repo.annotated(p, "Controller", "RestController") for p in line):
                continue
            prefixes = next((m[0] for m in (self.mapping(p.annotations, p) for p in line) if m), [""])
            seen = set()
            for owner in line:
                for method in owner.methods:
                    key = (method.name, tuple(base_name(p.type).split(".")[-1] for p in method.params))
                    if key in seen:
                        continue
                    seen.add(key)
                    versions = [method] + [m for p in repo.lineage(owner)[1:] for m in p.methods
                                           if m.name == method.name and len(m.params) == len(method.params)]
                    found = next((m for m in (self.mapping(v.annotations, v.owner) for v in versions) if m), None)
                    if not found:
                        for note in (a for v in versions for a in v.annotations):
                            custom = repo.resolve(note.name, owner)
                            if custom and self.mapping(custom.annotations, custom):
                                warnings.append(f"{t.name}.{method.name} uses the custom mapping @{note.name}; "
                                                "its endpoint is not listed")
                        continue
                    for prefix in prefixes:
                        for path in found[0]:
                            endpoint = Endpoint(self.join(prefix, path), found[1], t, method.name)
                            self._describe(endpoint, method, versions)
                            self.endpoints.append(endpoint)

    def _xml_endpoints(self):
        repo, seen = self.repo, set()
        for bean in repo.beans:
            routes = [(n, bean) for n in bean.names if n.startswith("/")]
            if bean.cls.endswith("SimpleUrlHandlerMapping"):
                routes += [(url, repo.bean_by_name.get(target, target)) for url, target in bean.maps]
            for url, target in routes:
                t = repo.type_of_bean(target)
                if not t:
                    name = target.cls or target.names[0] if isinstance(target, Bean) else target
                    if isinstance(target, Bean) or name:
                        warnings.append(f"{url} in {bean.file} points to '{name}', which is not in the repository")
                    continue
                if (url, t) in seen:
                    continue
                seen.add((url, t))
                self.legacy_controllers.add(t)
                endpoint = Endpoint(self.join("", url), "", t, "")
                self._describe_legacy(endpoint, t, target if isinstance(target, Bean) else None)
                self.endpoints.append(endpoint)

    # ---- reading handler code
    def code_of(self, start_methods, controller):
        """Handler bodies plus the helper methods they call on the same controller."""
        available, inherited, seen = [], [], set()
        for t in self.repo.lineage(controller):
            for m in t.methods:
                key = (m.name, tuple(simple(p.type) for p in m.params))
                if m.span:
                    (inherited if key in seen else available).append(m)
                    seen.add(key)
        result, queue = [], list(start_methods)
        while queue:
            method = queue.pop(0)
            if method in result or not method.span:
                continue
            result.append(method)
            file, (start, end) = method.owner.file, method.span
            for m in re.compile(r"((?<![\w.])|\bthis\s*\.\s*|\bsuper\s*\.\s*)(\w+)\s*\(").finditer(file.masked, start, end):
                if re.search(r"\bnew\s+$", file.masked[max(start, m.start() - 8):m.start()]):
                    continue
                count = len(split_top(file.clean[m.end():file.pairs.get(m.end() - 1, m.end())]))
                pool = available + inherited if m[1].startswith("super") else available
                queue += [x for x in pool if x.name == m[2] and self.accepts(x, count)]
            for name in re.findall(r"\bthis\s*::\s*(\w+)", file.masked[start:end]):
                queue += [x for x in available if x.name == name]
        return result

    @staticmethod
    def accepts(method, count):
        if method.params and method.params[-1].varargs:
            return count >= len(method.params) - 1
        return count == len(method.params)

    def variables(self, method):
        """Local names -> type text ('=expr' for var, '' when one name is used with several types)."""
        body = method.owner.file.masked[slice(*method.span)] if method.span else ""
        found = [(p.name, p.type) for p in method.params]
        for m in re.finditer(r"(?<![\w.])((?:[a-z_]\w*\.)*[A-Z][\w.]*(?:\s*<[^;=(){}]*>)?(?:\s*\[\s*\])?)\s+(\w+)\s*(?=[=;:])", body):
            found.append((m[2], m[1]))
        for m in re.finditer(r"(?<![\w.])var\s+(\w+)\s*=\s*([^;]+);", body):
            found.append((m[1], "=" + m[2]))
        result = {}
        for name, kind in found:
            result[name] = kind if result.get(name, kind) == kind else ""
        return result

    def infer(self, expr, method, depth=0):
        """Type of an expression when the code states it; '' when it does not."""
        expr = expr.strip()
        if not expr or depth > 6:
            return ""
        repo, owner = self.repo, method.owner
        again = lambda e: self.infer(e, method, depth + 1)
        if re.fullmatch(r'"(?:\\.|[^"\\])*"', expr):
            return "String"
        pairs = match_brackets(strip_java(expr)[1])
        m = re.match(r"new\s+([\w.]+)\s*(<[^()]*>)?\s*\(", expr)
        if m:
            close = pairs.get(m.end() - 1, len(expr))
            rest = expr[close + 1:].strip()
            if rest and not (rest[0] == "{" and rest[-1] == "}"):
                return ""                                      # new X().other() is not an X
            if m[1] in WRAPPERS:
                args = split_top(expr[m.end():close])
                return again(args[0]) if len(args) > 1 or (args and m[1] in RESPONSE_WRAPPERS) else ""
            return m[1] + (m[2] if m[2] and m[2] != "<>" else "")
        m = re.fullmatch(r"\(\s*([A-Z][\w.<>, ]*)\s*\)\s*[\w.]+(?:\([\s\S]*\))?", expr)
        if m:
            return m[1]
        if re.fullmatch(r"\w+", expr):
            local_names = self.variables(method)
            if expr in local_names:
                declared = local_names[expr]
                return again(declared[1:]) if declared[:1] == "=" else declared
            field = repo.field_of(owner, expr)[1]
            return field.type if field else ""
        m = re.match(r"(?:this\.)?(?:(\w+)\s*\.\s*)?(\w+)\s*\(", expr)
        if m and pairs.get(m.end() - 1) == len(expr) - 1:
            count, target = len(split_top(expr[m.end():-1])), owner
            if m[1]:
                declared = again(m[1])
                target = repo.resolve(declared or m[1], repo.field_of(owner, m[1])[0] or owner)
            for t in repo.lineage(target) if target else []:
                returns = {c.returns for c in t.methods if c.name == m[2] and self.accepts(c, count)}
                if returns:
                    found = returns.pop()
                    return "" if returns or is_opaque(self.unwrap(found)) else found
        return ""

    def returns_of(self, method):
        """The expressions after 'return' in one method."""
        if not method.span:
            return []
        file, (start, end), out = method.owner.file, method.span, []
        for m in re.compile(r"\breturn\b").finditer(file.masked, start, end):
            pos = m.end()
            while pos < end and file.masked[pos] != ";":
                pos = file.pairs.get(pos, pos) + 1
            out.append(file.clean[m.end():pos].strip())
        return out

    def body_arguments(self, method):
        """Arguments of ResponseEntity.ok(...) and .body(...), also inside lambdas."""
        if not method.span:
            return []
        file = method.owner.file
        calls = re.compile(r"(?:\bResponseEntity\s*\.\s*ok|\.\s*body)\s*\(").finditer(file.masked, *method.span)
        found = [file.clean[m.end():file.pairs.get(m.end() - 1, m.end())].strip() for m in calls]
        return [f for f in found if f]

    def add_type(self, display, types, type_text, ctx):
        text = short_type(type_text)
        if text and text not in display:
            display.append(text)
        for name in re.findall(r"[\w.]+", type_text):
            t = self.repo.resolve(name, ctx)
            if t and t not in types:
                types.append(t)

    def unwrap(self, type_text):
        while base_name(type_text).split(".")[-1] in WRAPPERS and type_args(type_text):
            type_text = type_args(type_text)[0]
        return type_text

    def text_of(self, expr, method, depth=0):
        """Values of a view expression -> (names, True when some value is not known)."""
        expr, names, unknown = expr.strip(), [], False
        masked = JAVA_TOKEN.sub(lambda m: "_" * len(m[0]), expr)
        if "?" in masked and depth < 5:                        # condition ? a : b
            first = masked.index("?")
            level, middle = 0, -1
            for i in range(first + 1, len(masked)):
                level += (masked[i] == "?") + (masked[i] in "([{") - (masked[i] in ")]}")
                if masked[i] == ":" and level == 0:
                    middle = i
                    break
                level -= masked[i] == ":"
            if middle < 0:
                return [], True
            parts = [self.text_of(e, method, depth + 1) for e in (expr[first + 1:middle], expr[middle + 1:])]
            return parts[0][0] + parts[1][0], parts[0][1] or parts[1][1]
        if re.fullmatch(r"\w+", expr) and expr in self.variables(method) and depth < 5:
            body = method.owner.file.clean[slice(*method.span)]
            values = re.findall(rf"(?<![\w.]){expr}\s*=(?!=)\s*([^;]+);", body)
            for value in values:
                more, missing = self.text_of(value, method, depth + 1)
                names, unknown = names + more, unknown or missing
            return names, unknown or not values
        if expr.startswith('"') or re.fullmatch(r"[A-Za-z_][\w.]*", expr) and expr != "null":
            for value in self.repo.strings(expr, method.owner):
                if re.fullmatch(r"<[^>]*>", value):
                    unknown = True
                else:
                    names.append(value)
            return names, unknown
        return [], True

    def view_arguments(self, methods):
        """What the code passes to new ModelAndView(...) and setViewName(...)."""
        found = []
        for method in methods:
            file = method.owner.file
            for m in re.compile(r"(?:\bnew\s+ModelAndView|\.\s*setViewName)\s*\(").finditer(file.masked, *method.span):
                args = split_top(file.clean[m.end():file.pairs.get(m.end() - 1, m.end())])
                redirect = re.fullmatch(r'new\s+RedirectView\s*\(\s*"([^"]*)"[\s\S]*\)', args[0]) if args else None
                if args:
                    found.append((f'"redirect:{redirect[1]}"' if redirect else args[0], method))
        return found

    def set_views(self, ep, pairs, unknown=False):
        for expr, method in pairs:
            names, missing = self.text_of(expr, method)
            ep.views += names
            unknown = unknown or missing
        ep.views = unique(ep.views)
        return "View: " + ", ".join(ep.views + ([UNKNOWN] if unknown or not ep.views else []))

    # ---- filling in one endpoint
    def _describe(self, ep, method, versions):
        repo, owner = self.repo, method.owner
        params = []
        for i, p in enumerate(method.params):                  # annotations may sit on the interface
            params.append((p, [a for v in versions for a in v.params[i].annotations]))
        methods = self.code_of([method], ep.controller)

        # Request object, by Spring's own binding rules
        bodies, forms, unclear = [], [], []
        for p, notes in params:
            names = {a.name for a in notes}
            base, target = simple(p.type), repo.resolve(p.type, owner)
            source = owner.file.imports.get(base, "")
            model = next((a for a in notes if a.name == "ModelAttribute"), None)
            if names & {"RequestBody", "RequestPart"} or base in ("HttpEntity", "RequestEntity"):
                bodies.append(p)
            elif model and base[:1].isupper() and base != "String":
                forms.append(p)
            elif not names - {"Valid", "Validated"}:
                if target and target.kind in ("class", "record") and not target.abstract:
                    forms.append(p)
                elif target and target.kind != "enum" or not target and source and not source.startswith(
                        ("java.", "javax.", "jakarta.", "org.springframework.")):
                    unclear.append(p)                          # bound object or a custom argument resolver?
        for p in bodies + forms:
            self.add_type(ep.request, ep.request_types, self.unwrap(p.type), owner)
        ep.request += [undetermined(short_type(p.type)) for p in unclear]
        if not ep.request:
            self._parsed_request(ep, methods)

        self._response(ep, method, versions, methods)
        self._implementations(ep, methods, versions)

    def _parsed_request(self, ep, methods):
        reads_input = False
        for m in methods:
            body = m.owner.file.masked[slice(*m.span)]
            for found in re.finditer(r"\b(?:readValue|fromJson|parseObject|unmarshal)\s*\([^;]*?,\s*([\w.]+)\.class", body):
                self.add_type(ep.request, ep.request_types, found[1], m.owner)
            for p in m.params:
                if simple(p.type) in ("HttpServletRequest", "ServletRequest", "WebRequest", "NativeWebRequest"):
                    reads_input |= bool(re.search(
                        rf"\b{p.name}\s*\.\s*(?:getParameter\w*|getReader|getInputStream|getParts?)\s*\(", body))
        if reads_input and not ep.request:
            ep.request.append(undetermined("read by hand from the servlet request"))

    def is_validator(self, t):
        return ends_with(t.name, ("validator", "validatorimpl")) or bool(
            self.repo.super_names(t) & {"Validator", "SmartValidator", "ConstraintValidator"})

    # ---- @CommandHandler(command = ..., validator = ...)
    def _command_handlers(self):
        """Every @CommandHandler in the repository: (annotation, class it is in, method or None)."""
        found = []
        for t in self.repo.types:
            found += [(a, t, None) for a in t.annotations if a.name == "CommandHandler"]
            found += [(a, t, m) for m in t.methods for a in m.annotations if a.name == "CommandHandler"]
        return found

    def annotation_values(self, expr, ctx):
        """Texts of an annotation value: "x", "<x>", X.class, a constant, or a {list} of them."""
        expr = expr.strip()
        if expr.startswith("{") and expr.endswith("}"):
            return [v for part in split_top(expr[1:-1]) for v in self.annotation_values(part, ctx)]
        if not expr:
            return []
        if re.fullmatch(r"[\w.]+\s*\.\s*class", expr):
            return [short_type(re.sub(r"\s*\.\s*class$", "", expr))]
        text = (self.repo.strings(expr, ctx) or [""])[0].strip()
        if '"' not in expr and text == f"<{expr}>":            # a constant that is not in the repository
            return [undetermined(expr)]
        inside = re.fullmatch(r"<\s*(.*?)\s*>", text)
        return [v for v in [inside[1] if inside else text] if v]

    def _find_command_handlers(self, ep, methods, versions, called):
        """Settled: on the endpoint itself or on what it calls. Else matched by command or request type."""
        repo, line = self.repo, self.repo.lineage(ep.controller)
        own = list(versions) + list(methods)
        called_names = {(t, name) for t, names in called for name in names}
        called_types = {t for t, _ in called}
        settled = [h for h in self.command_handlers if h[2] in own or (h[2] is None and h[1] in line)
                   or (h[2] is None and h[1] in called_types) or (h[2] is not None and (h[1], h[2].name) in called_names)]
        if settled:
            return settled, True
        used, texts = set(ep.request_types), set()
        for m in methods:
            body = m.owner.file.masked[slice(*m.span)]
            used |= {repo.resolve(n, m.owner) for n in re.findall(r"(?<![\w.])[A-Z]\w*", body)}
            clean = m.owner.file.clean[slice(*m.span)]
            texts |= set(re.findall(r'"((?:\\.|[^"\\\n])*)"', clean))
            for constant in re.findall(r"\b[A-Z]\w*\.[A-Z][A-Z0-9_]*\b(?!\s*\()", body):
                texts |= set(repo.strings(constant, m.owner))
        used.discard(None)
        by_command, by_request = [], []
        for handler in self.command_handlers:
            note, t, method = handler
            expr = note.values.get("command", "")
            classes = {repo.resolve(n, t) for n in re.findall(r"([\w.]+?)\s*\.\s*class\b", expr)} - {None}
            values = set(self.annotation_values(expr, t))
            names = {n for u in used for n in (u.name, u.name[:1].lower() + u.name[1:])}
            if classes & used or t in used or (not classes and values & (texts | names)):
                by_command.append(handler)
            takes = [p.type for p in method.params] if method else [a for x in t.supers for a in type_args(x)]
            if {repo.resolve(x, t) for x in takes} & set(ep.request_types):
                by_request.append(handler)
        found = by_command or by_request
        return found, len(found) == 1

    def _read_command_handlers(self, ep, found, settled):
        rows = {"command": [], "validator": []}
        for note, t, _ in found:
            self.linked.add(id(note))
            for key, texts in rows.items():
                texts += self.annotation_values(note.values.get(key, ""), t)
        for key, column in (("command", ep.command), ("validator", ep.validation)):
            texts = unique(rows[key])
            column += texts if settled or not texts else [undetermined(" | ".join(texts))]
        if found:
            ep.handlers.append(unique(t for _, t, _ in found if t not in self.repo.lineage(ep.controller)))

    def _typed_handlers(self, ep, methods):
        """Command classes the code uses, and the classes declared as Handler<ThatCommand>."""
        repo = self.repo
        for m in methods:
            for name in unique(re.findall(r"(?<![\w.])[A-Z]\w*", m.owner.file.masked[slice(*m.span)])
                               + [simple(p.type) for p in m.params]):
                command = repo.resolve(name, m.owner) if ends_with(name, ("command", "cmd")) else None
                handlers = [t for t in repo.types if command and not t.abstract and not self.is_validator(t) and any(
                    repo.resolve(a, t) == command for x in t.supers for a in type_args(x))]
                if handlers and handlers not in ep.handlers:
                    ep.handlers.append(handlers)

    EMPTY_RESPONSE = r"(?:ResponseEntity\s*\.[^;]*?\.\s*build\s*\(\s*\)|new\s+ResponseEntity\s*(?:<[^()]*>)?\s*\(\s*HttpStatus\.\w+\s*\))"

    def _response(self, ep, method, versions, methods):
        repo, owner = self.repo, method.owner
        declared = self.unwrap(method.returns)
        base = simple(declared)
        as_body = any(a.name == "ResponseBody" for v in versions for a in v.annotations) or any(
            repo.annotated(t, "RestController", "ResponseBody") for t in repo.lineage(ep.controller)
        ) or simple(method.returns) in ("ResponseEntity", "HttpEntity") + tuple(RESPONSE_WRAPPERS)
        if base in VIEW_TYPES or (base == "String" and not as_body):
            pairs, unknown = self.view_arguments(methods), False
            if base == "String":
                for expr in self.returns_of(method):
                    helper = [m for m in methods if m is not method and simple(m.returns) == "String"
                              and re.match(rf"(?:this\.)?{m.name}\s*\(", expr)]
                    pairs += [(e, m) for m in helper for e in self.returns_of(m)] if helper else [(expr, method)]
            ep.response = [self.set_views(ep, pairs, unknown)]
        elif base.lower() == "void":
            self._written_response(ep, methods, as_body)
        elif is_opaque(declared):
            self._inferred_response(ep, method, methods)
        else:
            self.add_type(ep.response, ep.response_types, declared, owner)

    def _written_response(self, ep, methods, as_body):
        """void handlers: the object, if any, is written to the servlet response."""
        writes = False
        for m in methods:
            file = m.owner.file
            for call in re.compile(r"\b(writeValue|writeValueAsString|toJson)\s*\(").finditer(file.masked, *m.span):
                args = split_top(file.clean[call.end():file.pairs.get(call.end() - 1, call.end())])
                value = args[1 if call[1] == "writeValue" and len(args) > 1 else 0] if args else ""
                found = self.unwrap(self.infer(value, m))
                writes = True
                if not is_opaque(found):
                    self.add_type(ep.response, ep.response_types, found, m.owner)
            writes |= any(simple(p.type) in ("HttpServletResponse", "ServletResponse", "Writer", "OutputStream",
                                             "PrintWriter") for p in m.params)
        if writes and not ep.response:
            ep.response = [undetermined("written by hand to the servlet response")]
        elif not writes and not as_body:
            path = re.sub(r"\.\w+$", "", ep.url.strip("/"))     # Spring derives the view name from the URL
            ep.views = [path] if path and not re.search(r"[{*?<$]", path) else []
            ep.response = [f"View: {path if ep.views else UNKNOWN}"]

    def _inferred_response(self, ep, method, methods):
        """Return type is ?, Object or similar: read what the code really returns."""
        unknown = False
        followed = [method] + [m for m in methods if m is not method and is_opaque(self.unwrap(m.returns))
                               and simple(m.returns) != "void"]
        for m in followed:
            arguments = self.body_arguments(m)
            for expr in arguments + self.returns_of(m):
                found = self.unwrap(self.infer(expr, m))
                if not is_opaque(found):
                    self.add_type(ep.response, ep.response_types, found, m.owner)
                    continue
                if expr in arguments:
                    unknown = True
                    continue
                rest = re.sub(rf"\.\s*orElse\s*\(\s*{self.EMPTY_RESPONSE}\s*\)", "", expr)
                explained = (expr in ("", "null") or re.fullmatch(self.EMPTY_RESPONSE, expr)
                             or not re.search(r"\.\s*orElse(?:Get)?\s*\(", rest) and (
                                 re.search(r"\bResponseEntity\s*\.\s*ok\s*\(\s*[^)\s]|\.\s*body\s*\(|\breturn\b", rest)
                                 or any(h is not m and re.search(rf"(?:^(?:this\.)?{h.name}\s*\(|this\s*::\s*{h.name}\b)", rest)
                                        for h in followed)))
                unknown = unknown or not explained
        if unknown:
            ep.response.append(undetermined(short_type(method.returns)))

    def collaborators(self, methods, ctx):
        """(declared type, implementation candidates, called methods) for each object the code calls."""
        repo, found = self.repo, []
        for m in methods:
            body = m.owner.file.masked[slice(*m.span)]
            local_names = self.variables(m)
            for name in unique(re.findall(r"(?<![\w.])(?:this\s*\.\s*)?(\w+)\s*(?:\.|::)", body)):
                owner, field = repo.field_of(m.owner, name)
                if not field or (name in local_names and not re.search(rf"\bthis\s*\.\s*{name}\b", body)):
                    continue
                called = set(re.findall(rf"(?<![\w.])(?:this\s*\.\s*)?{re.escape(name)}\s*(?:\.|::)\s*(\w+)", body))
                found += [(t, [t], called) for t in repo.injected_group(field, owner)]
                declared = repo.resolve(field.type, owner)
                if declared and declared.kind != "enum" and declared != ctx and not self.is_validator(declared):
                    found.append((declared, repo.implementations(
                        declared, field, ctx if repo.xml_beans_of.get(ctx) else owner), called))
            for target, _ in repo.looked_up(m.owner.file, m.owner, m.span):
                if target:
                    found.append((target, [target], set()))
        return found

    def implementation_text(self, declared, options):
        if len(options) == 1:
            return options[0].name
        if options:
            return undetermined(f"{declared.name}: {' | '.join(t.name for t in options)}")
        if self.repo.dao_evidence(declared):
            return declared.name                               # Spring Data / MyBatis: no class exists
        return undetermined(f"{declared.name}: no implementation found")

    def classes_named(self, name, ctx):
        """Classes that a command text can mean: a bean name, a visible class, or a class name in the repository."""
        found = self.repo.type_of_bean(name) or self.repo.resolve(name, ctx)
        wanted = {name, name[:1].upper() + name[1:]}
        return [found] if found else [t for t in self.repo.types if t.name in wanted or t.fqn == name]

    def _used_commands(self, methods, called):
        """Command classes the endpoint itself calls or mentions."""
        used = [t for t, _ in called]
        for m in methods:
            names = re.findall(r"(?<![\w.])[A-Z]\w*", m.owner.file.masked[slice(*m.span)])
            used += [self.repo.resolve(n, m.owner) for n in names]
        return [t for t in unique(used) if type_from_name(t.name) == "Command"]

    def _services(self, found, commands):
        """({service: [implementation texts]}, [problems]) for the command classes of one endpoint."""
        repo, places, problems = self.repo, [], []
        for note, holder, method in found:
            on_controller = any(repo.annotated(p, "Controller", "RestController") for p in repo.lineage(holder))
            if not on_controller:
                places.append((holder, method))
            for name in self.annotation_values(note.values.get("command", ""), holder):
                named = self.classes_named(name, holder)
                options = unique(o for t in named for o in repo.concrete(t))
                if len(options) == 1:
                    places.append((options[0], None))
                elif options:
                    problems.append(undetermined(f"{name}: {len(options)} classes match"))
                elif on_controller and not commands and not name.startswith(UNKNOWN):
                    problems.append(undetermined(f"{name}: command class not found"))
        places += [(o, None) for t in commands for o in repo.concrete(t) if len(repo.concrete(t)) == 1]
        self.places = [(t, only) for t, only in unique(places) if not only or (t, None) not in places]
        services = {}
        for t, only in places:
            if (t, None) in places and only:
                continue                                       # the whole class is read anyway
            starts = [only] if only else [m for p in repo.lineage(t) for m in p.methods if m.span]
            for name, texts in self._services_in(self.code_of(starts, t), t, [] if only else repo.lineage(t)).items():
                services[name] = unique(services.get(name, []) + texts)
        return services, unique(problems)

    def _services_in(self, methods, ctx, classes):
        """Services used by these methods, or imported or named anywhere in the files of these classes."""
        repo, declared, outside = self.repo, {}, {}
        own = set(repo.lineage(ctx))                           # a class is not a service that it calls

        def add(type_text, owner, field=None):
            for name in re.findall(r"[\w.]+", type_text):
                t, last = repo.resolve(name, owner), name.split(".")[-1]
                if t:
                    options = repo.implementations(t, field or Field(name, "", "", []), ctx if repo.xml_beans_of.get(ctx) else owner)
                    if t not in own and any(x in repo.services for x in [t] + options):
                        if t not in declared or field and len(options) == 1:
                            declared[t] = options
                elif type_from_name(last) == "Service":        # from a library or another repository
                    source = name if "." in name else owner.file.imports.get(last, "")
                    if not source.startswith(("java.", "javax.", "jakarta.", "org.springframework.")) and last not in (
                            "ExecutorService", "ScheduledExecutorService", "CompletionService"):
                        outside[last] = [undetermined(f"{last}: no implementation found")]

        for m in methods:
            body = m.owner.file.masked[slice(*m.span)]
            words = set(re.findall(r"(?<![\w.])(?:this\s*\.\s*)?(\w+)\b(?!\s*\()", body))
            local_names = self.variables(m)
            for word in sorted(words):
                owner, field = repo.field_of(m.owner, word)
                if field and (word not in local_names or re.search(rf"\bthis\s*\.\s*{word}\b", body)):
                    add(field.type, owner, field if simple(field.type) not in CONTAINERS else None)
                    for t in repo.injected_group(field, owner):
                        add(t.name, t)
            for p in m.params:
                if p.name in words:
                    add(p.type, m.owner)
            # class names in the code, except a mere constant such as OrderService.LIMIT
            for name in re.findall(r"(?<![\w.])(?:[a-z_]\w*\.)*[A-Z]\w*\b(?!\s*\.\s*[A-Z][A-Z0-9_]*\b(?!\s*\())", body):
                add(name, m.owner)
            for count_at in re.finditer(r"(?:(?<![\w.])|\bthis\s*\.\s*)(\w+)\s*\(\s*\)\s*\.", body):
                getter = next((g for p in repo.lineage(ctx) for g in p.methods if g.name == count_at[1] and not g.params), None)
                if getter:
                    add(getter.returns, getter.owner)
            for target, _ in repo.looked_up(m.owner.file, m.owner, m.span):
                if target and target not in own and any(x in repo.services for x in repo.lineage(target)):
                    declared[target] = [target]                # the bean name settles the implementation
        for t in classes:
            for field in t.fields.values():
                add(field.type, t, field if simple(field.type) not in CONTAINERS else None)
        for file in unique(t.file for t in classes):
            names = set(file.imports.values()) | {source.rpartition(".")[0] for source in file.static_imports.values()}
            names |= set(re.findall(r"(?<![\w.@])(?:[a-z_]\w*\.)*[A-Z]\w*", file.masked[file.code_start:]))
            for name in sorted(names):
                add(name, next(t for t in classes if t.file is file))
        # an interface and its implementation in the same code are one service
        for t in list(declared):
            for parent in repo.lineage(t)[1:]:
                if parent in declared and t in declared:
                    group = [x for x in declared if x is not parent and parent in repo.lineage(x)]
                    declared[parent] = [x for x in group if not x.abstract] or declared[parent]
                    several = len(declared[parent]) > 1
                    outside[parent.name] = [x.name for x in declared[parent]] if several else None
                    for x in group:
                        del declared[x]
        result = {t.name: outside.get(t.name) or [self.implementation_text(t, options)] for t, options in declared.items()}
        return {**result, **{n: texts for n, texts in outside.items() if texts and n not in result}}

    def _implementations(self, ep, methods, versions=()):
        data = set(ep.request_types + ep.response_types)
        called = []
        for declared, options, names in self.collaborators(methods, ep.controller):
            if declared in data:
                continue
            called += [(t, names) for t in unique([declared] + (options if len(options) == 1 else []))]
            ep.impl.append(self.implementation_text(declared, options))
        found, settled = self._find_command_handlers(ep, methods, versions, called)
        self._read_command_handlers(ep, found, settled)
        if settled:                                            # each one applies, none is a mere candidate
            ep.handlers = [[t] for handlers in ep.handlers for t in handlers if not t.abstract]
        self._typed_handlers(ep, methods)
        services, problems = self._services(found, self._used_commands(methods, called))
        self._code_lines(ep, settled or not found, problems)
        names = sorted(services)
        ep.services = (names if settled or not found or not names else [undetermined(" | ".join(names))]) + problems
        ep.command, ep.validation = unique(ep.command), unique(ep.validation)
        for handlers in ep.handlers:
            if len(handlers) > 1:
                ep.impl.append(undetermined(" | ".join(h.name for h in handlers)))
            ep.impl += [h.name for h in handlers] if len(handlers) == 1 else []
        if settled or not found:
            ep.impl += [text for texts in services.values() for text in texts]
        ep.impl = unique(ep.impl)

    # ---- code lines of the process function
    def _code_lines(self, ep, settled, problems):
        """Fill the Entity Function and Application Logging columns from the command classes in self.places."""
        repo, starts = self.repo, []
        for t, only in self.places:
            found, seen = [only] if only else [], set()
            for m in [] if only else [m for p in repo.lineage(t) for m in p.methods if m.span and m.name in PROCESS_FUNCTIONS]:
                key = (m.name, tuple(simple(p.type) for p in m.params))
                if key not in seen:                            # an overridden one only runs through super
                    seen.add(key)
                    found.append(m)
            if found:
                starts.append((t, found))
            else:
                self.without_process.append(t.name)
        if not settled and len(self.places) > 1:
            ep.entity_lines = ep.logging_lines = [undetermined(" | ".join(unique(t.name for t, _ in self.places)))]
            return
        code, notes = [], []                                   # [(class, method)], [(label, [methods per candidate])]
        for t, found in starts:
            own = self.code_of(found, t)
            code += [(t, m) for m in own]
            for m in own:
                for service, options, name, count in self._service_calls(m, t):
                    bodies = [(o, self._method_bodies(o, name, count)) for o in options]
                    if len(bodies) == 1:
                        code += [(o, x) for o, found_in in bodies for x in self.code_of(found_in, o)]
                    elif bodies:
                        notes.append((undetermined(f"{service.name}.{name}: {' | '.join(o.name for o in options)}"),
                                      [(o, x) for o, found_in in bodies for x in self.code_of(found_in, o)]))
        for column, find in ((ep.entity_lines, self._entity_uses), (ep.logging_lines, self._logging_calls)):
            done = set()
            for t, m in code:
                if m not in done:
                    done.add(m)
                    column += self.statements(m, find(m, t))
            column += unique(note for note, methods in notes if any(find(m, t) for t, m in methods))
            column += problems

    def _method_bodies(self, t, name, count):
        """The function that runs when t.name(...) is called with this many arguments; same-count overloads all stay."""
        for p in self.repo.lineage(t):
            found = [m for m in p.methods if m.span and m.name == name and self.accepts(m, count)]
            if found:
                return found
        return []

    def _service_calls(self, method, ctx):
        """(service, implementation candidates, function, argument count) for each service call in the method."""
        repo, file, calls = self.repo, method.owner.file, []
        own = set(repo.lineage(ctx))
        for m in re.compile(r"(?:\.|::)\s*(\w+)\b\s*(\(?)").finditer(file.masked, *method.span):
            if not m[2] and not m[0].startswith("::"):
                continue
            start = self.expression_start(file, m.start())
            text, at = file.clean[start:m.start()], start
            service = self.type_at(text, method, at, ctx)
            if not service or service in own:
                continue
            options = self._behind(text, method, at, ctx, service)
            if not any(x in repo.services for x in [service] + options):
                continue
            if m[2]:
                counts = [len(split_top(file.clean[m.end():file.pairs.get(m.end() - 1, m.end())]))]
            else:
                counts = sorted({len(x.params) for o in options for p in repo.lineage(o) for x in p.methods if x.name == m[1]})
            calls += [(service, options, m[1], count) for count in counts]
        return calls

    def _behind(self, text, method, at, ctx, service, depth=0):
        """Classes that can be behind a service expression; one when the code settles it."""
        repo, owner = self.repo, method.owner
        text = re.sub(r"^this\s*\.\s*", "", text.strip())
        if re.fullmatch(r"\w+", text) and depth < 4:
            declared = self.declaration(text, method, at)
            if declared:
                body, base = owner.file.masked[slice(*method.span)], method.span[0]
                values = []
                for m in re.finditer(rf"(?<![\w.]){re.escape(text)}\s*=(?!=)\s*([^;]*)", body):
                    if self.declaration(text, method, base + m.end()) != declared:
                        continue
                    value = owner.file.clean[base + m.start(1):base + m.end(1)].strip()
                    if value != "null":
                        values.append(self._behind(value, method, base + m.start(1), ctx, service, depth + 1))
                return unique(o for v in values for o in v) or repo.concrete(service)
            holder, field = repo.field_of(owner, text)
            if field:
                return repo.implementations(service, field, ctx if repo.xml_beans_of.get(ctx) else holder)
        made = re.match(r"new\s+([\w.]+)", text)
        if made and repo.resolve(made[1], owner):
            return [repo.resolve(made[1], owner)]
        found = [t for t, _ in repo.looked_up(owner.file, owner, (at, at + len(text)))]
        if len(found) == 1 and found[0] and not found[0].abstract and service in repo.lineage(found[0]):
            return found                                       # the bean name settles the implementation
        return repo.concrete(service)

    def is_entity(self, name, ctx):
        """True when the name is a type that the file tab classifies as Entity."""
        t = self.repo.resolve(name, ctx)
        if t:
            rel = t.file.rel
            main = next((x for x in t.file.types if x.name == rel.rsplit("/", 1)[-1][:-5]), t.file.types[0])
            return java_type(rel, main)[0] == "Entity"
        last = simple(name)                                    # from a library or another repository
        source = name if "." in name else (ctx.file.imports.get(last) or "")
        if last in WRAPPERS or source.startswith(("java.", "javax.", "jakarta.", "org.springframework.", "org.apache.")):
            return False
        prefixed = last.lower().startswith(tuple(p.lower() for p in ENTITY_PREFIXES))
        return (bool(source) or prefixed) and java_type(last + ".java", None)[0] == "Entity"

    def _entity_uses(self, method, ctx):
        """Positions in the method where an entity type, or a value of one, is used."""
        file, owner, found = method.owner.file, method.owner, []
        for m in re.compile(r"(?<![\w.])(?:[a-z_]\w*\.)*[A-Z]\w*").finditer(file.masked, *method.span):
            if self.is_entity(m[0], owner):
                found.append((m.start(), m.end()))
        for m in re.compile(r"(?<![\w.])(this\s*\.\s*)?([a-z_$]\w*)\b(?!\s*\()").finditer(file.masked, *method.span):
            kind, where = self.variable_type(m[2], method, m.start(), ctx, bool(m[1]))
            if kind and self.is_entity(kind, where):
                found.append((m.start(), m.end()))
        for m in re.compile(r"\b\w+\s*\(").finditer(file.masked, *method.span):
            close = file.pairs.get(m.end() - 1)
            if close:
                start = self.expression_start(file, close + 1)
                kind, where = self.type_text_at(file.clean[start:close + 1], method, start, ctx)
                if kind and self.is_entity(kind, where):
                    found.append((m.start(), m.end()))
        return sorted(found)

    def _logging_calls(self, method, ctx):
        """Positions of the calls to a logging function; the logging function itself is not read."""
        if method.name in LOGGING_FUNCTIONS:
            return []
        file, names = method.owner.file, "|".join(map(re.escape, LOGGING_FUNCTIONS))
        return [(m.start(), file.pairs.get(m.end() - 1, m.end() - 1) + 1) for m in re.compile(
            rf"\b(?:{names})\s*\(|(?<=::)\s*(?:{names})\b").finditer(file.masked, *method.span)]

    @staticmethod
    def expression_start(file, end):
        """Start of the call chain that ends at this position: a.b(c).d, ((X) y), new X(z)."""
        code, back = file.masked, file.openers()
        pos = end
        while True:
            at = pos
            while at > 0 and code[at - 1].isspace():
                at -= 1
            if at and code[at - 1] == ")" and at - 1 in back:
                at = back[at - 1]
                word = re.search(r"(\w*)\s*$", code[max(0, at - 200):at])
                if word[1] and word[1] not in ("return", "if", "while", "for", "switch", "throw", "else", "catch", "assert"):
                    at -= len(word[0])
            else:
                word = re.search(r"\w*$", code[max(0, at - 200):at])
                if not word[0]:
                    return pos
                at -= len(word[0])
            pos = at
            before = code[max(0, at - 200):at]
            dot = re.search(r"\.\s*$", before)
            if not dot:
                new = re.search(r"\bnew\s+$", before)
                return pos - len(new[0]) if new else pos
            pos = at - len(dot[0])

    LOCAL = re.compile(r"(?<![\w.])((?:[a-z_]\w*\.)*[A-Z][\w.]*(?:\s*<[^;=(){}]*>)?(?:\s*\[\s*\])*|var)\s+"
                       r"(\w+)\s*(?=[=;:,)&|])")

    def _locals(self, method):
        """{name: [(position, type text, span of the initial value, end of its scope)]} of one method, read once."""
        if method in self._local_cache:
            return self._local_cache[method]
        file, (begin, end), found = method.owner.file, method.span, defaultdict(list)
        blocks = sorted((o, c) for o, c in file.pairs.items() if begin <= o and c <= end)
        open_blocks, k = [], 0
        for m in self.LOCAL.finditer(file.masked, begin, end):
            while k < len(blocks) and blocks[k][0] < m.start():
                open_blocks.append(blocks[k])
                k += 1
            open_blocks = [x for x in open_blocks if x[1] >= m.end()]
            first, last = open_blocks[-1] if open_blocks else (None, end)
            if first is not None and file.masked[first] == "(":    # for (X x : ...), catch, try, (X x) -> ...
                rest = re.compile(r"\s*(?:->\s*)?").match(file.masked, last + 1).end()
                if file.masked[rest] == "{":
                    last = file.pairs.get(rest, last)
                elif re.search(r"\b(?:if|while)\s*$", file.masked[max(0, first - 10):first]):
                    last = end                                 # if (!(o instanceof X x)) return;
                else:
                    last = file.masked.find(";", rest, end)
            value = re.compile(r"\s*=\s*([^;]*)").match(file.masked, m.end())
            found[m[2]].append((m.start(), m[1], value and (value.start(1), value.end(1)), last))
        self._local_cache[method] = found
        return found

    def declaration(self, name, method, at):
        """The local variable (see _locals) or parameter that a name means at this position, or None."""
        known = [d for d in self._locals(method).get(name, ()) if d[0] <= at <= d[3]]
        if known:
            return known[-1]
        param = next((p for p in method.params if p.name == name), None)
        return (-1, param.type, None, None) if param else None

    def variable_type(self, name, method, at, ctx, of_this=False, depth=0):
        """(type text, class whose imports apply) of a variable at this position; ('', None) when unknown."""
        declared = None if of_this else self.declaration(name, method, at)
        if declared:
            if declared[1] != "var":
                return declared[1], method.owner
            if not declared[2] or depth > 6:
                return "", None
            start, end = declared[2]
            return self.type_text_at(method.owner.file.clean[start:end], method, start, ctx, depth + 1)
        owner, field = self.repo.field_of(method.owner, name)
        return (field.type, owner) if field else ("", None)

    def type_at(self, text, method, at, ctx):
        kind, where = self.type_text_at(text, method, at, ctx)
        return self.repo.resolve(kind, where) if kind else None

    def type_text_at(self, text, method, at, ctx, depth=0):
        """(type text, class whose imports apply) of an expression when the code states it."""
        repo, owner, unknown = self.repo, method.owner, ("", None)
        at += len(text) - len(text.lstrip())
        text = text.strip()
        if not text or depth > 12:
            return unknown
        masked, again = strip_java(text)[1], lambda t, offset: self.type_text_at(t, method, at + offset, ctx, depth + 1)
        pairs = match_brackets(masked)
        m = re.match(r"\(\s*((?:[a-z_]\w*\.)*[A-Z][\w.]*(?:\s*<[\w\s.,<>?]*>)?(?:\[\s*\])*)\s*\)\s*(?=[\w(])", masked)
        if m:                                                  # a cast holds for the whole chain after it
            return m[1], owner
        if text[0] == "(" and pairs.get(0) == len(text) - 1:
            return again(text[1:-1], 1)
        m = re.fullmatch(r"(this\s*\.\s*)?([a-z_$]\w*)", text)
        if m:
            return self.variable_type(m[2], method, at, ctx, bool(m[1]), depth + 1) if m[2] not in ("this", "null") else (
                (ctx.name, ctx) if m[2] == "this" else unknown)
        if re.fullmatch(r"(?:[a-z_]\w*\.)*[A-Z]\w*(?:\.[A-Z]\w*)*", text) and repo.resolve(text, owner):
            return text, owner                                 # a static call
        m = re.match(r"new\s+([\w.]+)\s*(<[^()]*>)?\s*\(", masked)
        if m and pairs.get(m.end() - 1) == len(text) - 1:
            return m[1], owner
        opener = next((o for o, c in pairs.items() if c == len(text) - 1), None)
        name = re.search(r"(\w+)\s*$", masked[:opener]) if opener is not None else None
        if not name:
            return unknown
        head, args = masked[:name.start()].rstrip(), text[opener + 1:-1]
        given = split_top(args)
        if name[1] in BEAN_LOOKUPS and given:
            of_class = re.fullmatch(r"([\w.]+)\s*\.\s*class", given[-1])
            if of_class:
                return of_class[1], owner
            names = repo.strings(given[0], owner)
            bean = repo.type_of_bean(names[0]) if names else None
            if bean:
                return bean.name, bean
        if head.endswith("."):
            kind, where = again(text[:len(head) - 1], 0)
        elif head:
            return unknown                                     # an operator: not one call chain
        else:
            kind, where = ctx.name, ctx
        if not kind:
            return unknown
        if simple(kind) in CONTAINERS | {"Optional", "Iterator", "ArrayList", "LinkedList", "HashMap"}:
            inside = type_args(kind)
            return (inside[-1], where) if inside and name[1] in (
                "get", "next", "getFirst", "getLast", "remove", "orElse", "orElseThrow", "orElseGet") else unknown
        target = repo.resolve(kind, where)
        for t in repo.lineage(target) if target else []:
            returns = {c.returns for c in t.methods if c.name == name[1] and self.accepts(c, len(given))}
            if returns:
                return (returns.pop(), t) if len(returns) == 1 else unknown
        return unknown

    @staticmethod
    def statements(method, uses):
        """The whole statements that hold these positions, in code order, each as one line without comments."""
        if not uses:
            return []
        file, (begin, end) = method.owner.file, method.span
        code, back, parts, stack, start, last = file.masked, file.openers(), [], [], begin, ""
        for i in range(begin, end):
            ch = code[i]
            if ch == "(":
                stack.append(ch)
            elif ch == "{":
                before = last
                if before and before in "]=,(" or (before == "{" and stack[-1:] == ["array"]):
                    stack.append("array")                      # new X[] { a, b } is part of the statement
                else:
                    stack.append(ch)
                    parts.append((start, i + 1))
                    start = i + 1
            elif ch in ")}":
                if (stack.pop() if stack else "") == "{":
                    parts.append((start, i))
                    start = i + 1
            elif ch == ";" and stack[-1:] != ["("]:
                parts.append((start, i + 1))
                start = i + 1
            last = last if ch.isspace() else ch
        parts.append((start, end))
        starts = [p[0] for p in parts]
        part_at = lambda pos: parts[bisect_right(starts, pos) - 1]
        spans = []
        for first, final in uses:
            a, b = part_at(first)[0], part_at(final - 1)[1]
            while True:                                        # the tail of f(() -> { ... }, x) belongs to f
                heads = [back[i] for i in range(a, b) if code[i] == ")" and begin <= back.get(i, a) < a]
                if not heads:
                    break
                a = part_at(min(heads))[0]
            spans.append((a, b))
        kept = []                                              # without those inside another one
        for a, b in sorted(set(spans), key=lambda s: (s[0], -s[1])):
            if not kept or b > kept[-1][1]:
                kept.append((a, b))
        return [one_line(file.clean[a:b]) for a, b in kept]

    def _describe_legacy(self, ep, t, bean):
        repo = self.repo
        line = repo.lineage(t)
        constructors = [(c.owner, c.owner.file.clean[slice(*c.span)]) for p in line for c in p.constructors if c.span]
        value, _ = repo.bean_property(bean, "commandClass") if bean else (None, [])
        ctx = t
        if not value:
            for owner, body in constructors:
                m = re.search(r"\bsetCommandClass\s*\(\s*([\w.]+)\.class", body)
                if m:
                    value, ctx = m[1], owner
                    break
        if value:
            self.add_type(ep.request, ep.request_types, value, ctx)
        methods = [m for p in line for m in p.methods if m.span]
        action = re.sub(r"\.\w+$", "", ep.url.rsplit("/", 1)[-1])
        multi = "MultiActionController" in repo.super_names(t)
        starts = [m for m in methods if m.name == action] if multi else [m for m in methods if m.name in LEGACY_HANDLERS]
        if not starts or (multi and bean and any(repo.bean_property(bean, "methodNameResolver"))):
            ep.command = ep.validation = ep.request = ep.response = ep.services = ep.impl = [UNKNOWN]
            ep.entity_lines = ep.logging_lines = [UNKNOWN]
            ep.handler = UNKNOWN                               # the code does not show which method runs
            return
        ep.handler = ", ".join(unique(m.name for m in starts))
        code = self.code_of(starts, t)
        if not ep.request:
            self._parsed_request(ep, code)
        if multi:                                              # (request, response, command) signature
            for m in starts:
                for p in m.params[2:]:
                    if repo.resolve(p.type, m.owner):
                        self.add_type(ep.request, ep.request_types, p.type, m.owner)
        pairs, unknown = [], False
        for prop, getter in (("formView", "getFormView"), ("successView", "getSuccessView"), ("viewName", "getViewName")):
            value, _ = repo.bean_property(bean, prop) if bean else (None, [])
            ep.views += [value] if value else []
            for c in (c for p in line for c in p.constructors if c.span):
                text = c.owner.file.clean[slice(*c.span)]
                pairs += [(e, c) for e in re.findall(rf"\bset{prop[0].upper() + prop[1:]}\s*\(([^;]*)\)\s*;", text)]
        configured = bool(ep.views or pairs)
        for expr, m in self.view_arguments(code):
            if re.fullmatch(r"(?:this\.)?get(?:Form|Success)?View(?:Name)?\(\)", expr):
                unknown = unknown or not configured
            else:
                pairs.append((expr, m))
        self._written_response(ep, [m for m in code if re.search(
            r"\b(?:writeValue|writeValueAsString|toJson|getWriter|getOutputStream)\s*\(",
            m.owner.file.masked[slice(*m.span)])], True)
        if pairs or ep.views or unknown or not ep.response:
            ep.response.append(self.set_views(ep, pairs, unknown))
        self._implementations(ep, code)

    # ---- which files do the endpoints reach?
    def statuses(self):
        """{file: (status, evidence)}. Two passes: settled links only, then every candidate as well."""
        if not self.endpoints:
            return {rel: (UNKNOWN, "no endpoint was found, so nothing can be compared") for rel in self.repo.files}
        settled = self.reach(False)
        possible = self.reach(True)
        for rel in settled:
            file = self.repo.java.get(rel)
            if file and (re.search(r'\bClass\s*\.\s*forName\s*\(\s*(?!\s|")', file.masked) or file.types and any(
                    not target for target, _ in self.repo.looked_up(file, file.types[0]))):
                warnings.append(f"{rel} picks a class by name at runtime, so some files it uses may be listed as Unmapped")
        result = {}
        for rel in self.repo.files:
            if rel in settled:
                result[rel] = ("Mapped", settled[rel])
            elif rel in possible:
                result[rel] = (UNKNOWN, "possible, not settled: " + possible[rel])
            else:
                result[rel] = ("Unmapped", "no endpoint leads to it")
        return result

    def reach(self, candidates):
        repo = self.repo
        reached, queue, waiting = {}, [], []

        def visit(t, why):
            if t and t.file.rel not in reached:
                reached[t.file.rel] = why
                queue.append(t.file)

        def visit_options(options, why):
            if len(options) == 1 or candidates:
                for option in options:
                    visit(option, why)

        for ep in self.endpoints:
            visit(ep.controller, f"handles {ep.url}")
            for handlers in ep.handlers:
                visit_options(handlers, f"command handler of {ep.url}")
        for t in repo.types:
            note = t.annotation("ControllerAdvice", "RestControllerAdvice")
            if note and (candidates or not note.values):       # without arguments it covers every controller
                visit(t, "controller advice")
        while queue or waiting:
            if not queue:                                      # abstract types that no field settled
                t = waiting.pop()
                options = repo.concrete(t)
                if not any(o.file.rel in reached for o in options):
                    visit_options(options, f"implements {t.name}")
                continue
            file = queue.pop()
            why = f"used by {file.rel.rsplit('/', 1)[-1]}"
            code = file.masked[file.code_start:]
            repo.ambiguous.clear()
            for name in sorted(set(re.findall(r"(?<![\w.])(?:[a-z_]\w*\.)*[A-Z]\w*(?:\.[A-Z]\w*)*", code))):
                t = repo.resolve(name, file)
                while not t and "." in name:
                    name = name.rpartition(".")[0]
                    t = repo.resolve(name, file)
                visit(t, why)
            for constant, source in file.static_imports.items():
                if re.search(rf"\b{re.escape(constant)}\b", code):
                    visit(repo.pick(source.rpartition(".")[0], file), why)
            for name in re.findall(r'\bforName\s*\(\s*"([\w.$]+)"', file.clean):
                visit(repo.pick(name.replace("$", "."), file), why)
            for target, _ in repo.looked_up(file, file.types[0]) if file.types else []:
                visit(target, why)
            for note, owner, _ in self.command_handlers:       # validator = "beanName" or a full class name
                if owner.file is file:
                    for key in ("command", "validator"):
                        for name in self.annotation_values(note.values.get(key, ""), owner):
                            visit_options(self.classes_named(name, file), why)
            for t in file.types:
                for field in t.fields.values():
                    declared = repo.resolve(field.type, t)
                    if declared:
                        visit_options(repo.implementations(declared, field, t), f"behind field {field.name} of {t.name}")
                    for option in repo.injected_group(field, t):
                        visit(option, f"behind field {field.name} of {t.name}")
                beans = repo.xml_beans_of.get(t, [])
                for bean in beans if len(beans) == 1 or candidates else []:
                    for refs in bean.refs.values():
                        for ref in refs:
                            visit(repo.type_of_bean(ref), f"wired into {t.name} in {bean.file.rsplit('/', 1)[-1]}")
                if t.abstract and t.kind != "@interface":
                    waiting.append(t)
            if candidates:
                for t in list(repo.ambiguous):
                    visit(t, why)
        self._reach_configs(reached, candidates)
        return reached

    def _reach_configs(self, reached, candidates):
        """Config is mapped when it serves a mapped class; it never pulls more classes in."""
        repo = self.repo
        reached_types = [t for t in repo.types if t.file.rel in reached]
        reached_names = {t.fqn for t in reached_types}
        for t in repo.types:
            if t.annotation("Configuration", "SpringBootApplication") and t.file.rel not in reached:
                for m in t.methods:
                    if m.span and any(a.name == "Bean" for a in m.annotations):
                        names = [m.returns] + re.findall(r"\bnew\s+([\w.]+)", t.file.masked[slice(*m.span)])
                        made = next((x for x in (repo.resolve(n, t) for n in names) if x and x.file.rel in reached), None)
                        if made:
                            reached[t.file.rel] = f"creates {made.name}"
                            break
        for rel, text in repo.xml_text.items():
            if repo.is_test(rel):
                continue
            names = set(re.findall(r"[\"'>\s]((?:\w+\.)+[A-Z][\w$.]*)", text)) & reached_names
            scans = [p for s in re.findall(r"<context:component-scan[^>]*base-package\s*=\s*\"([^\"]+)\"", text)
                     for p in re.split(r"[,;\s]+", s) if p]
            if names:
                reached[rel] = f"names {min(names)}"
            elif any(n.startswith(p.rstrip(".*") + ".") for p in scans for n in reached_names):
                reached[rel] = "component scan covers mapped classes"
        keys, prefixes = set(), set()
        for rel in list(reached):
            text = repo.java[rel].clean if rel in repo.java else repo.xml_text.get(rel, "")
            keys.update(re.findall(r"\$\{\s*([\w.\-]+)", text))
            keys.update(re.findall(r'\bgetProperty\s*\(\s*"([^"]+)"', text))
        for t in reached_types:
            note = t.annotation("ConfigurationProperties")
            if note:
                prefixes.update(repo.strings(note.values.get("prefix") or note.values.get("value") or "", t))
        used = defaultdict(list)                               # property key -> files that define it
        for rel, have in repo.properties.items():
            for key in have:
                if key in keys or any(key.startswith(p + ".") for p in prefixes if p):
                    used[key].append(rel)
        for key, found in sorted(used.items()):
            if len(found) == 1 or candidates:
                for rel in found:
                    reached.setdefault(rel, f"defines {key}")
        self._reach_views(reached, candidates)

    def _reach_views(self, reached, candidates):
        """A page is mapped when the configured view resolver leads to it."""
        repo = self.repo
        resolvers = []
        for bean in repo.beans:
            if re.search(r"(?:View|Template)Resolver$", bean.cls):
                resolvers.append((bean.values.get("prefix", ""), bean.values.get("suffix", "")))
        for text in repo.xml_text.values():
            for m in re.finditer(r"<mvc:jsp\b([^>]*)>", text):
                values = dict(re.findall(r'(prefix|suffix)\s*=\s*"([^"]*)"', m[1]))
                resolvers.append((values.get("prefix", "/WEB-INF/"), values.get("suffix", ".jsp")))
        for t in repo.types:                                   # registry.jsp("/WEB-INF/views/", ".jsp")
            for m in t.methods:
                if m.name == "configureViewResolvers" and m.span:
                    for args in re.findall(r"\.\s*jsp\s*\(([^)]*)\)", t.file.clean[slice(*m.span)]):
                        values = [repo.strings(a, t)[0] for a in split_top(args)] or ["/WEB-INF/", ".jsp"]
                        resolvers.append((values[0], values[-1]))
        for have in repo.properties.values():
            if "spring.mvc.view.prefix" in have or "spring.mvc.view.suffix" in have:
                resolvers.append((have.get("spring.mvc.view.prefix", ""), have.get("spring.mvc.view.suffix", "")))
        pages = [r for r in repo.files if r.lower().endswith((".jsp", ".jspx", ".html", ".ftl", ".ftlh", ".vm"))
                 and not repo.is_test(r)]
        for view in {v for ep in self.endpoints for v in ep.views if ":" not in v and "<" not in v}:
            targets = {re.sub(r"/+", "/", f"/{prefix}{view}{suffix}") for prefix, suffix in resolvers if prefix or suffix}
            for page in pages:
                exact = any(("/" + page).endswith(t) for t in targets) or re.search(
                    rf"(?:^|/)src/main/resources/templates/{re.escape(view.strip('/'))}\.\w+$", page)
                loose = ("/" + page.rsplit(".", 1)[0]).endswith("/" + re.sub(r"\.\w+$", "", view.strip("/")))
                if exact or (candidates and loose):
                    reached.setdefault(page, f"view {view}")


def read_properties(path):
    text = read_text(path)
    if path.suffix.lower() == ".properties":
        return dict(re.findall(r"^[ \t]*([^#!\s=:][^\s=:]*)[ \t]*[=:][ \t]*(.*?)[ \t\r]*$", text, re.M))
    keys, stack = {}, []
    for m in re.finditer(r"^( *)([\w.\-]+)\s*:(?:[ \t]+(.*?))?[ \t\r]*$", text, re.M):
        while stack and stack[-1][0] >= len(m[1]):
            stack.pop()
        stack.append((len(m[1]), m[2]))
        keys[".".join(name for _, name in stack)] = (m[3] or "").strip("\"'")
    return keys


# ------------------------------ Classification -------------------------------
def classify(rel, repo, mapper, requests, responses):
    """Return (classification or '', evidence)."""
    name = rel.rsplit("/", 1)[-1]
    named = type_from_name(name)
    if rel not in repo.java:
        dotted = "." + name.lower().rsplit(".", 1)[-1]
        if dotted in DB_SCHEMA_EXTENSIONS or name.lower().endswith(".hbm.xml"):
            return "DB Schema", "database file type"
        if rel in repo.xml_text:
            root = repo.xml_root.get(rel)
            if root in ("mapper", "sqlMap"):
                return "Mapper", f"XML root <{root}>"
            if root == "databaseChangeLog":
                return "DB Schema", "Liquibase change log"
            if named:
                return named, "filename"
            return ("Config", f"XML root <{root}>") if root in CONFIG_XML_ROOTS else ("", f"XML root <{root}> is not a known format")
        if dotted in CONFIG_EXTENSIONS:
            return "Config", f"{dotted} file"
        return "", "not a Java, database or config file"
    file = repo.java[rel]
    main_type = next((x for x in file.types if x.name == name[:-5]), file.types[0] if file.types else None)
    named, why = java_type(rel, main_type)
    if named:
        return named, why
    if not file.types or file.masked.count("{") != file.masked.count("}"):
        return "", "no class could be read from it"
    t = main_type
    if repo.annotated(t, "Controller", "RestController"):
        return "Controller", "controller annotation"
    if t in mapper.legacy_controllers:
        return "Controller", "a URL is wired to it in Spring XML"
    if t.annotation("Mapper"):
        return "Mapper", "@Mapper"
    if t.annotation("Service"):
        return "Service", "@Service"
    if repo.dao_evidence(t):
        return "DAO", repo.dao_evidence(t)
    if repo.annotated(t, "Configuration", "SpringBootApplication", "ConfigurationProperties"):
        return "Config", "configuration annotation"
    used = [label for label, group in (("Data Request", requests), ("Data Response", responses)) if t in group]
    if used:
        return ", ".join(used), "used so by an endpoint"
    return "", "neither the filename nor the code identifies it"


# ----------------------------------- Excel -----------------------------------
def write_sheet(ws, headers, rows, widths, status_column=None):
    fills = {"Mapped": PatternFill("solid", fgColor="E2EFDA"), "Unmapped": PatternFill("solid", fgColor="F8CBAD"),
             UNKNOWN: PatternFill("solid", fgColor="FFF2CC")}
    body, top = Font(name="Arial", size=10), Alignment(vertical="top", wrap_text=True)
    for r, row in enumerate([headers] + rows, 1):
        for c, value in enumerate(row, 1):
            cell = ws.cell(r, c)
            cell.value = ILLEGAL_CHARACTERS_RE.sub("", str(value))[:32767]
            cell.data_type = "s"                               # never let a name become a formula
            cell.font, cell.alignment = body, top
            if r > 1 and c == status_column:
                cell.fill = fills[value]
    for c, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = width
        head = ws.cell(1, c)
        head.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        head.fill = PatternFill("solid", fgColor="1F4E78")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"


def main():
    root, output = Path(REPOSITORY_FOLDER).expanduser(), Path(OUTPUT_FOLDER).expanduser()
    if not root.is_dir():
        sys.exit(f"REPOSITORY_FOLDER does not exist: {root}")
    root, output = root.resolve(), output.resolve()
    output.mkdir(parents=True, exist_ok=True)

    print(f"Scanning {root} ...")
    repo = Repository(root, output)
    mapper = Mapper(repo)
    status = mapper.statuses()
    requests = {t for ep in mapper.endpoints for t in ep.request_types}
    responses = {t for ep in mapper.endpoints for t in ep.response_types}

    files = []
    for rel in repo.files:
        if repo.is_test(rel):
            continue
        kind, kind_why = classify(rel, repo, mapper, requests, responses)
        mapping, mapping_why = status[rel]
        files.append([rel.rsplit("/", 1)[-1], kind, rel, mapping]
                     + ([f"{kind or 'Not identified'}: {kind_why}. {mapping}: {mapping_why}."] if ADD_EVIDENCE_COLUMN else []))
    order = {label: i for i, label in enumerate(CLASSIFICATION_TYPES)}
    files.sort(key=lambda f: (order.get(f[1].split(",")[0], len(order)), f[1], f[0].lower(), f[2]))
    headers = ["URL", "Command Class", "Validation", "Request Object", "Response Object", "Service Class", "Impl Class",
               "Entity Function", "Application Logging"]
    widths = [48, 30, 34, 34, 38, 34, 38, 80, 80]
    if ADD_CONTROLLER_COLUMNS:
        headers += ["HTTP Method", "Controller", "Controller Method"]
        widths += [14, 34, 30]
    rows = []
    for ep in sorted(mapper.endpoints, key=lambda e: (e.url, e.http, e.controller.name)):
        row = [ep.url] + [", ".join(v) or NO_VALUE for v in (ep.command, ep.validation, ep.request, ep.response, ep.services, ep.impl)]
        row += ["\n".join(v) or NO_VALUE for v in (ep.entity_lines, ep.logging_lines)]
        if max(map(len, row)) > 32767:
            warnings.append(f"{ep.url}: a cell has more text than Excel allows and is cut off at 32,767 characters")
        rows.append(row + [ep.http or "Any", ep.controller.name, ep.handler] if ADD_CONTROLLER_COLUMNS else row)

    book = Workbook()
    write_sheet(book.active, ["Filename", "Classification", "Filepath", "Mapped / Unmapped"]
                + (["Evidence"] if ADD_EVIDENCE_COLUMN else []), files, [42, 18, 95, 20] + [80] * ADD_EVIDENCE_COLUMN, 4)
    book.active.title = "File Summary"
    write_sheet(book.create_sheet("Endpoint Mapping"), headers, rows, widths)
    target = output / f"code_mapping_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    book.save(target)

    count = lambda value: sum(f[3] == value for f in files)
    print(f"Files: {len(files)}  mapped: {count('Mapped')}  unmapped: {count('Unmapped')}  "
          f"undetermined: {count(UNKNOWN)}  endpoints: {len(rows)}")
    if mapper.without_process:
        names = unique(mapper.without_process)
        print(f"Command classes without a {' / '.join(PROCESS_FUNCTIONS)} function, so without entity and logging lines: "
              f"{', '.join(names[:10])}{' ...' if len(names) > 10 else ''}. See PROCESS_FUNCTIONS.")
    wrapped = unique(m[1] for ep in mapper.endpoints for text in ep.response
                     for m in [re.match(r"(\w*Response\w*)<", text)] if m)
    if wrapped:
        print(f"Responses shown with a wrapper: {', '.join(wrapped)}. Add a name to RESPONSE_WRAPPERS to show only its content.")
    hidden = len(repo.files) - len(files)
    if hidden:
        print(f"Test files not shown: {hidden}")
    if not rows:
        print("No Spring endpoints were found, so every status is Undetermined. Check REPOSITORY_FOLDER and the framework.")
    for message in unique(warnings):
        print("Warning:", message)
    print(f"Saved {target}")


if __name__ == "__main__":
    main()
