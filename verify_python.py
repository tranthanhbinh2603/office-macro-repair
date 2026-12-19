import ast
import contextlib
import io
import os
import py_compile
import shutil
import subprocess
import sys
import tokenize
from pathlib import Path

if sys.platform == "win32":
    if isinstance(sys.stdout, io.TextIOWrapper):
        with contextlib.suppress(AttributeError, OSError, io.UnsupportedOperation):
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if isinstance(sys.stderr, io.TextIOWrapper):
        with contextlib.suppress(AttributeError, OSError, io.UnsupportedOperation):
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")

EXCLUDED_DIRS = {
    ".git",
    ".venv",
    "venv",
    "env",
    "__pycache__",
    ".pytest_cache",
    ".ruff_cache",
    ".mypy_cache",
    "build",
    "dist",
    "node_modules",
    "batch_fixit_gui",
}

SCRIPT_PATH = Path(__file__).resolve()
SCRIPT_NAME = SCRIPT_PATH.name
PROJECT_ROOT = SCRIPT_PATH.parent
UV_ENV_VAR = "OFFICE_MACRO_REPAIR_UV_ENV"


def in_project_venv() -> bool:
    try:
        venv = (PROJECT_ROOT / ".venv").resolve()
        return venv == Path(sys.prefix).resolve()
    except OSError:
        return False


def find_uv() -> str | None:
    found = shutil.which("uv")
    if found:
        return found
    name = "uv.exe" if os.name == "nt" else "uv"
    candidate = Path.home() / ".local" / "bin" / name
    if candidate.is_file():
        return str(candidate)
    return None


def reenter_under_uv() -> None:
    if in_project_venv():
        return
    uv = find_uv()
    if uv is None:
        print("[FAIL] uv is not installed; install it once with:")
        print("         winget install --id=astral-sh.uv -e")
        raise SystemExit(1)
    if os.environ.get(UV_ENV_VAR) == "1":
        print(f"[FAIL] interpreter is not the project venv: {sys.prefix}")
        raise SystemExit(1)
    env = dict(os.environ)
    env[UV_ENV_VAR] = "1"
    completed = subprocess.run(
        [uv, "run", "python", str(SCRIPT_PATH), *sys.argv[1:]],
        check=False,
        cwd=str(PROJECT_ROOT),
        env=env,
    )
    raise SystemExit(completed.returncode)


def ensure_dependencies() -> None:
    missing = []
    try:
        subprocess.run(
            [sys.executable, "-m", "ruff", "--version"],
            check=True,
            capture_output=True,
        )
    except subprocess.SubprocessError, OSError:
        missing.append("ruff")

    if not shutil.which("pyright"):
        try:
            subprocess.run(
                [sys.executable, "-m", "pyright", "--version"],
                check=True,
                capture_output=True,
            )
        except subprocess.SubprocessError, OSError:
            missing.append("pyright")

    try:
        subprocess.run(
            [sys.executable, "-m", "mypy", "--version"],
            check=True,
            capture_output=True,
        )
    except subprocess.SubprocessError, OSError:
        missing.append("mypy")

    if not missing:
        return
    uv = find_uv()
    if uv is None:
        print(f"[FAIL] Missing tools: {', '.join(missing)}; uv is not installed")
        raise SystemExit(1)
    try:
        subprocess.run(
            [uv, "sync", "--group", "dev", "--quiet"],
            check=True,
            cwd=str(PROJECT_ROOT),
        )
    except subprocess.SubprocessError as e:
        print(f"[FAIL] uv sync failed: {e}")
        raise SystemExit(1) from None
    still_missing = [
        tool
        for tool in missing
        if subprocess.run(
            [sys.executable, "-m", tool, "--version"],
            check=False,
            capture_output=True,
        ).returncode
        != 0
    ]
    if still_missing:
        print(f"[FAIL] Still missing after uv sync: {', '.join(still_missing)}")
        raise SystemExit(1)


class DocstringRemover(ast.NodeTransformer):
    @staticmethod
    def _strip(node):
        if not node.body:
            return node
        first = node.body[0]
        if (
            isinstance(first, ast.Expr)
            and isinstance(first.value, ast.Constant)
            and isinstance(first.value.value, str)
        ):
            if len(node.body) == 1:
                node.body[0] = ast.Pass()
            else:
                node.body.pop(0)
        return node

    def visit_Module(self, node):
        self.generic_visit(node)
        return self._strip(node)

    def visit_FunctionDef(self, node):
        self.generic_visit(node)
        return self._strip(node)

    def visit_AsyncFunctionDef(self, node):
        self.generic_visit(node)
        return self._strip(node)

    def visit_ClassDef(self, node):
        self.generic_visit(node)
        return self._strip(node)


def find_py_files(root_dir: Path) -> list[Path]:
    py_files = []
    for dirpath, dirnames, filenames in os.walk(root_dir):
        dirnames[:] = [
            d for d in dirnames if d not in EXCLUDED_DIRS and not d.startswith(".")
        ]
        for filename in filenames:
            if filename.endswith(".py") and filename != SCRIPT_NAME:
                py_files.append(Path(dirpath) / filename)
    return py_files


def remove_comments_and_docstrings(source: str) -> tuple[str, int, int]:
    comments_count = 0
    try:
        tokens = list(tokenize.tokenize(io.BytesIO(source.encode("utf-8")).readline))
        comments_count = sum(1 for t in tokens if t.type == tokenize.COMMENT)
    except tokenize.TokenError, UnicodeEncodeError:
        pass

    try:
        tree = ast.parse(source)
    except SyntaxError:
        return source, comments_count, 0

    docstrings_count = 0
    for node in ast.walk(tree):
        if (
            isinstance(
                node,
                (ast.Module, ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef),
            )
            and node.body
        ):
            first = node.body[0]
            if (
                isinstance(first, ast.Expr)
                and isinstance(first.value, ast.Constant)
                and isinstance(first.value.value, str)
            ):
                docstrings_count += 1

    remover = DocstringRemover()
    cleaned_tree = remover.visit(tree)
    ast.fix_missing_locations(cleaned_tree)
    unparsed = ast.unparse(cleaned_tree)

    if not unparsed.endswith("\n") and unparsed.strip():
        unparsed += "\n"

    return unparsed, comments_count, docstrings_count


def process_clean_files(py_files: list[Path]) -> tuple[int, int]:
    total_comments = 0
    total_docstrings = 0
    for file_path in py_files:
        try:
            with open(file_path, encoding="utf-8") as f:
                original = f.read()

            cleaned, c_count, d_count = remove_comments_and_docstrings(original)
            total_comments += c_count
            total_docstrings += d_count

            if c_count > 0 or d_count > 0:
                ast.parse(cleaned)
                with open(file_path, "w", encoding="utf-8", newline="") as f:
                    f.write(cleaned)
        except SyntaxError as e:
            print(f"  [FAIL] Syntax error while parsing {file_path.name}: {e}")
        except (OSError, UnicodeDecodeError) as e:
            print(f"  [FAIL] Error reading/writing {file_path.name}: {e}")
    return total_comments, total_docstrings


def run_pep8_format(py_files: list[Path]) -> bool:
    file_strs = [str(p) for p in py_files]
    try:
        subprocess.run(
            [
                sys.executable,
                "-m",
                "ruff",
                "check",
                "--select",
                "I",
                "--fix",
                *file_strs,
            ],
            check=False,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        res = subprocess.run(
            [sys.executable, "-m", "ruff", "format", *file_strs],
            check=False,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        if res.returncode != 0:
            print("  [WARN] ruff format reported errors.")
            return False
        return True
    except (subprocess.SubprocessError, OSError) as e:
        print(f"  [WARN] Failed to execute ruff format: {e}")
        return False


def run_ruff_linter(py_files: list[Path]) -> bool:
    file_strs = [str(p) for p in py_files]
    try:
        res = subprocess.run(
            [
                sys.executable,
                "-m",
                "ruff",
                "check",
                "--extend-select",
                "I,BLE,A,ARG,B,SIM,S,RUF,RET",
                "--ignore",
                "S404,S603,S607,BLE001,S110,S112,SIM105,UP031,ARG005,RET504",
                *file_strs,
            ],
            check=False,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        if res.returncode != 0:
            print("Ruff linter issues found:")
            output = (res.stdout or "").strip()
            for line in output.splitlines():
                if line.strip():
                    print(f"  {line}")
            return False
        return True
    except (subprocess.SubprocessError, OSError) as e:
        print(f"  [WARN] Failed to run ruff check: {e}")
        return False


def run_deep_ast_inspections(py_files: list[Path]) -> bool:
    all_ok = True
    for file_path in py_files:
        try:
            with open(file_path, encoding="utf-8") as f:
                src = f.read()
            tree = ast.parse(src)
        except SyntaxError, OSError:
            continue

        file_issues = []

        for func in ast.walk(tree):
            if isinstance(func, (ast.FunctionDef, ast.AsyncFunctionDef)):
                for i, stmt in enumerate(func.body[:-1]):
                    if (
                        isinstance(stmt, ast.Assign)
                        and len(stmt.targets) == 1
                        and isinstance(stmt.targets[0], ast.Name)
                    ):
                        var_name = getattr(stmt.targets[0], "id", "")
                        next_stmt = func.body[i + 1]
                        if isinstance(next_stmt, ast.If):
                            has_b = any(
                                isinstance(s, ast.Assign)
                                and any(
                                    isinstance(t, ast.Name)
                                    and getattr(t, "id", None) == var_name
                                    for t in s.targets
                                )
                                for s in next_stmt.body
                            )
                            has_o = any(
                                isinstance(s, ast.Assign)
                                and any(
                                    isinstance(t, ast.Name)
                                    and getattr(t, "id", None) == var_name
                                    for t in s.targets
                                )
                                for s in next_stmt.orelse
                            )
                            if has_b and has_o:
                                msg = f"Local variable '{var_name}' value is not used"
                                file_issues.append((stmt.lineno, msg))

        getattr_none_vars = set()
        for walk_node in ast.walk(tree):
            if (
                isinstance(walk_node, ast.Assign)
                and isinstance(walk_node.value, ast.Call)
                and getattr(getattr(walk_node.value, "func", None), "id", None)
                == "getattr"
                and len(walk_node.value.args) >= 3
                and isinstance(walk_node.value.args[2], ast.Constant)
                and getattr(walk_node.value.args[2], "value", 1) is None
            ):
                for t in getattr(walk_node, "targets", []):
                    if isinstance(t, ast.Name):
                        getattr_none_vars.add(getattr(t, "id", ""))
            if (
                isinstance(walk_node, ast.Call)
                and isinstance(getattr(walk_node, "func", None), ast.Name)
                and getattr(getattr(walk_node, "func", None), "id", None)
                in getattr_none_vars
            ):
                call_id = getattr(getattr(walk_node, "func", None), "id", "")
                msg = f"'None' object is not callable (variable '{call_id}')"
                file_issues.append((walk_node.lineno, msg))

        funcs_returning_none = set()
        for fnode in ast.walk(tree):
            if isinstance(fnode, ast.FunctionDef):
                for r in ast.walk(fnode):
                    if (
                        isinstance(r, ast.Return)
                        and isinstance(r.value, ast.Constant)
                        and r.value.value is None
                    ):
                        funcs_returning_none.add(fnode.name)
        var_from_none = {}
        for node in ast.walk(tree):
            if (
                isinstance(node, ast.Assign)
                and isinstance(node.value, ast.Call)
                and isinstance(getattr(node.value, "func", None), ast.Name)
                and getattr(getattr(node.value, "func", None), "id", None)
                in funcs_returning_none
            ):
                for t in node.targets:
                    if isinstance(t, ast.Name):
                        var_from_none[getattr(t, "id", "")] = getattr(
                            getattr(node.value, "func", None), "id", ""
                        )
            if (
                isinstance(node, ast.Attribute)
                and isinstance(node.value, ast.Name)
                and getattr(node.value, "id", None) in var_from_none
            ):
                msg = (
                    "Member 'None' of 'Any | None' does not have attribute"
                    f" '{node.attr}'"
                )
                file_issues.append((node.lineno, msg))

        for node in ast.walk(tree):
            if (
                isinstance(node, ast.Attribute)
                and node.attr == "value"
                and isinstance(node.value, ast.Subscript)
                and isinstance(node.value.value, ast.Attribute)
                and node.value.value.attr == "body"
            ):
                msg = "Unresolved attribute reference 'value' for class 'stmt'"
                file_issues.append((node.lineno, msg))

        if file_path.name != SCRIPT_NAME:
            for node in ast.walk(tree):
                if (
                    isinstance(node, ast.Attribute)
                    and isinstance(node.value, ast.Attribute)
                    and isinstance(node.value.value, ast.Attribute)
                    and getattr(node.value.value, "attr", None) == "windll"
                ):
                    msg = f"Cannot find reference '{node.attr}' in '_DLLT'"
                    file_issues.append((node.lineno, msg))

            for node in ast.walk(tree):
                if (
                    isinstance(node, ast.Constant)
                    and isinstance(node.value, str)
                    and "\\}" in node.value
                ):
                    msg = "Redundant character escape '\\}' in RegExp"
                    file_issues.append((node.lineno, msg))

            for fnode in ast.walk(tree):
                if isinstance(fnode, (ast.FunctionDef, ast.AsyncFunctionDef)):
                    rets = [r for r in ast.walk(fnode) if isinstance(r, ast.Return)]
                    has_expr = any(r.value is not None for r in rets)
                    has_bare = any(r.value is None for r in rets)
                    if has_expr and has_bare:
                        msg = "'return' without value is inconsistent with other paths"
                        for r in rets:
                            if r.value is None:
                                file_issues.append((r.lineno, msg))

            for fnode in ast.walk(tree):
                if isinstance(fnode, (ast.FunctionDef, ast.AsyncFunctionDef)):
                    outer_vars = set()
                    for c in ast.walk(fnode):
                        if isinstance(c, ast.Assign) and c != fnode:
                            for t in c.targets:
                                if isinstance(t, ast.Name):
                                    outer_vars.add(t.id)
                    for inner in ast.walk(fnode):
                        if (
                            isinstance(inner, (ast.FunctionDef, ast.AsyncFunctionDef))
                            and inner != fnode
                        ):
                            for arg in inner.args.args:
                                if arg.arg in outer_vars:
                                    msg = f"Shadows name '{arg.arg}' from outer scope"
                                    file_issues.append((arg.lineno, msg))

            unannotated_funcs_psutil: dict[str, set[str]] = {}
            for walk_f in ast.walk(tree):
                f_args_obj = getattr(walk_f, "args", None)
                f_args_list = getattr(f_args_obj, "args", []) if f_args_obj else []
                if (
                    isinstance(walk_f, (ast.FunctionDef, ast.AsyncFunctionDef))
                    and f_args_list
                ):
                    first_arg = f_args_list[0]
                    if first_arg.annotation is None:
                        attrs = set()
                        for n in ast.walk(walk_f):
                            if (
                                isinstance(n, ast.Attribute)
                                and isinstance(n.value, ast.Name)
                                and n.value.id == "psutil"
                            ):
                                attrs.add(n.attr)
                        expected = {
                            "process_iter",
                            "NoSuchProcess",
                            "AccessDenied",
                            "ZombieProcess",
                        }
                        if expected.issubset(attrs):
                            unannotated_funcs_psutil[walk_f.name] = expected

            for node in ast.walk(tree):
                if (
                    isinstance(node, ast.Call)
                    and isinstance(node.func, ast.Name)
                    and node.func.id in unannotated_funcs_psutil
                    and node.args
                ):
                    first = node.args[0]
                    if isinstance(first, ast.Constant) and isinstance(first.value, str):
                        msg = (
                            f"Type 'Literal[\"{first.value}\"]' doesn't have expected"
                            " attributes 'process_iter', 'NoSuchProcess',"
                            " 'AccessDenied', 'ZombieProcess'"
                        )
                        file_issues.append((node.lineno, msg))

            def is_path_call(call_node):
                func_attr = getattr(call_node, "func", None)
                if not (
                    isinstance(call_node, ast.Call)
                    and isinstance(func_attr, ast.Attribute)
                ):
                    return False
                func_val = getattr(func_attr, "value", None)
                is_path = (
                    isinstance(func_val, ast.Name) and func_val.id == "path"
                ) or (isinstance(func_val, ast.Attribute) and func_val.attr == "path")
                return func_attr.attr in ("basename", "dirname") and is_path

            for node in ast.walk(tree):
                if (
                    isinstance(node, ast.BinOp)
                    and isinstance(node.op, ast.Add)
                    and (
                        (
                            isinstance(node.left, ast.Constant)
                            and isinstance(node.left.value, str)
                            and is_path_call(node.right)
                        )
                        or (
                            isinstance(node.right, ast.Constant)
                            and isinstance(node.right.value, str)
                            and is_path_call(node.left)
                        )
                    )
                ):
                    msg = (
                        "No overload of '__add__' matches the arguments."
                        " Argument types: (str | bytes | str | bytes |"
                        " LiteralString). Expected one of: (value:"
                        " LiteralString), (value: str)"
                    )
                    file_issues.append((node.lineno, msg))

            for node in ast.walk(tree):
                if isinstance(node, ast.Call):
                    is_join = (
                        isinstance(node.func, ast.Attribute)
                        and node.func.attr == "join"
                        and (
                            (
                                isinstance(node.func.value, ast.Name)
                                and node.func.value.id == "path"
                            )
                            or (
                                isinstance(node.func.value, ast.Attribute)
                                and node.func.value.attr == "path"
                            )
                        )
                    )
                    if is_join and len(node.args) >= 2:
                        has_binop_add = any(
                            isinstance(a, ast.BinOp)
                            and isinstance(a.op, ast.Add)
                            and (is_path_call(a.left) or is_path_call(a.right))
                            for a in node.args
                        )
                        if has_binop_add:
                            msg = (
                                "No overload of 'join' matches the arguments."
                                " Argument types: (str | bytes | str | bytes |"
                                " LiteralString, LiteralString | str). Expected one"
                                " of: (a: LiteralString, *paths: LiteralString), (a:"
                                " str | PathLike[str], *paths: str | PathLike[str]),"
                                " (a: bytes | PathLike[bytes], *paths: bytes |"
                                " PathLike[bytes]), (path: LiteralString, *paths:"
                                " LiteralString), (path: str | PathLike[str], *paths:"
                                " str | PathLike[str]), (path: bytes |"
                                " PathLike[bytes], *paths: bytes | PathLike[bytes])"
                            )
                            file_issues.append((node.lineno, msg))

            for fnode in ast.walk(tree):
                if isinstance(fnode, (ast.FunctionDef, ast.AsyncFunctionDef)):
                    open_vars = set()
                    for n in fnode.body:
                        for sub in ast.walk(n):
                            if isinstance(sub, (ast.FunctionDef, ast.AsyncFunctionDef)):
                                continue
                            if isinstance(sub, ast.With):
                                for item in sub.items:
                                    if isinstance(item.optional_vars, ast.Name):
                                        open_vars.add(item.optional_vars.id)
                    if open_vars:
                        for n in fnode.body:
                            for sub in ast.walk(n):
                                if isinstance(
                                    sub, (ast.FunctionDef, ast.AsyncFunctionDef)
                                ):
                                    continue
                                if (
                                    isinstance(sub, ast.For)
                                    and isinstance(sub.target, ast.Name)
                                    and sub.target.id in open_vars
                                ):
                                    loop_var = sub.target.id
                                    for call in ast.walk(sub):
                                        if (
                                            isinstance(call, ast.Call)
                                            and isinstance(call.func, ast.Attribute)
                                            and call.func.attr == "join"
                                            and any(
                                                isinstance(arg, ast.Name)
                                                and arg.id == loop_var
                                                for arg in call.args
                                            )
                                        ):
                                            msg = (
                                                f"No overload of 'join' matches the"
                                                f" arguments. Variable '{loop_var}' has"
                                                " conflicting type from previous"
                                                " with-statement ('TextIOWrapper')"
                                            )
                                            if (call.lineno, msg) not in file_issues:
                                                file_issues.append((call.lineno, msg))

        try:
            tokens = list(tokenize.tokenize(io.BytesIO(src.encode("utf-8")).readline))
            for tok_i, tok in enumerate(tokens[:-1]):
                if tok.type == tokenize.NAME and tok.string == "return":
                    next_tok = tokens[tok_i + 1]
                    if (
                        next_tok.type == tokenize.OP
                        and next_tok.string == "("
                        and next_tok.start[0] == tok.start[0]
                    ):
                        same_line_toks = [
                            t for t in tokens if t.start[0] == tok.start[0]
                        ]
                        if any(t.string == ")" for t in same_line_toks):
                            file_issues.append(
                                (
                                    tok.start[0],
                                    "Remove redundant parentheses",
                                )
                            )
        except tokenize.TokenError, UnicodeEncodeError:
            pass

        if file_issues:
            all_ok = False
            print(f"Deep code inspection issues found in {file_path.name}:")
            for line, msg in file_issues:
                print(f"  Line {line}: {msg}")

    return all_ok


def run_pyright_type_checker(py_files: list[Path]) -> bool:
    file_strs = [str(p) for p in py_files]
    cmd = (
        ["pyright", "--warnings", *file_strs]
        if shutil.which("pyright")
        else [sys.executable, "-m", "pyright", "--warnings", *file_strs]
    )

    try:
        res = subprocess.run(
            cmd,
            check=False,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        if res.returncode != 0:
            print("Pyright type checker issues found:")
            output = (res.stdout or "").strip()
            for line in output.splitlines():
                if line.strip():
                    print(f"  {line}")
            return False
        return True
    except (subprocess.SubprocessError, OSError) as e:
        print(f"  [WARN] Failed to run pyright: {e}")
        return False


def run_mypy_type_checker(py_files: list[Path]) -> bool:
    file_strs = [str(p) for p in py_files]
    cmd = [
        sys.executable,
        "-m",
        "mypy",
        "--check-untyped-defs",
        "--ignore-missing-imports",
        *file_strs,
    ]

    try:
        res = subprocess.run(
            cmd,
            check=False,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
        )
        if res.returncode != 0:
            print("Mypy type checker issues found:")
            output = (res.stdout or "").strip()
            for line in output.splitlines():
                if line.strip():
                    print(f"  {line}")
            return False
        return True
    except (subprocess.SubprocessError, OSError) as e:
        print(f"  [WARN] Failed to run mypy: {e}")
        return False


def run_byte_compile(py_files: list[Path]) -> bool:
    all_compiled = True
    for file_path in py_files:
        try:
            py_compile.compile(str(file_path), doraise=True)
        except py_compile.PyCompileError as e:
            print(f"  [FAIL] Bytecode compilation error in {file_path.name}: {e}")
            all_compiled = False
    return all_compiled


def main() -> None:
    root_dir = Path(__file__).resolve().parent
    reenter_under_uv()
    ensure_dependencies()
    py_files = find_py_files(root_dir)
    _comments, _docstrings = process_clean_files(py_files)

    all_py_files = [*py_files, SCRIPT_PATH]
    format_ok = run_pep8_format(all_py_files)
    ruff_ok = run_ruff_linter(all_py_files)
    deep_ok = run_deep_ast_inspections(all_py_files)
    pyright_ok = run_pyright_type_checker(all_py_files)
    mypy_ok = run_mypy_type_checker(all_py_files)
    compile_ok = run_byte_compile(all_py_files)

    if not (
        format_ok and ruff_ok and deep_ok and pyright_ok and mypy_ok and compile_ok
    ):
        print("\nVerification FAILED: Errors or warnings detected.")
        sys.exit(1)

    print(
        "\nVerification PASSED: 0 errors, 0 warnings, all files compiled successfully."
    )


if __name__ == "__main__":
    main()
