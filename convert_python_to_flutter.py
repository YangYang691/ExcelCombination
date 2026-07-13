# convert_python_to_flutter.py
# Usage: python convert_python_to_flutter.py "C:\\path\\to\\Travel Apps.zip"
# Output: converted_full_flutter.zip in same folder as the input zip's parent folder

import sys, os, zipfile, shutil, re, textwrap, json
from pathlib import Path

# >>> HARD-CODE YOUR ZIP FILE PATH HERE <<<
zip_path = Path(r"C:\Users\ngyyang\Downloads\Travel Apps.zip").resolve()

if not zip_path.exists():
    print("Zip not found:", zip_path)
    sys.exit(1)


workdir = zip_path.with_suffix("")  # e.g. Travel Apps
extract_dir = workdir / "extracted_python"
outdir = zip_path.parent / "converted_full_flutter"
zip_out = zip_path.parent / "converted_full_flutter.zip"

# cleanup previous
shutil.rmtree(extract_dir, ignore_errors=True)
shutil.rmtree(outdir, ignore_errors=True)
if zip_out.exists():
    zip_out.unlink()

os.makedirs(extract_dir, exist_ok=True)
os.makedirs(outdir, exist_ok=True)

print("Extracting", zip_path, "→", extract_dir)
with zipfile.ZipFile(zip_path, 'r') as z:
    z.extractall(extract_dir)

# find .db (prefer user.db)
found_db = None
for db_candidate in ("user.db", "your_db.db"):
    p = extract_dir / db_candidate
    if p.exists():
        found_db = p
        break

if not found_db:
    for p in extract_dir.rglob("*.db"):
        found_db = p
        break

assets_db_dir = outdir / "assets" / "database"
assets_db_dir.mkdir(parents=True, exist_ok=True)
if found_db:
    shutil.copy2(found_db, assets_db_dir / "user.db")
    print("Copied DB:", found_db, "→", assets_db_dir / "user.db")
else:
    # create an empty placeholder
    open(assets_db_dir / "user.db", "wb").close()
    print("No DB found — created placeholder at", assets_db_dir / "user.db")

# create pubspec.yaml
pubspec = textwrap.dedent("""\
name: converted_full_flutter
description: Converted Flutter app (auto-generated)
publish_to: 'none'
version: 0.0.1
environment:
  sdk: ">=2.18.0 <4.0.0"

dependencies:
  flutter:
    sdk: flutter
  sqflite: ^2.2.8+4
  path: ^1.8.4

dev_dependencies:
  flutter_test:
    sdk: flutter

flutter:
  uses-material-design: true
  assets:
    - assets/database/user.db
""")
(outdir / "pubspec.yaml").write_text(pubspec, encoding="utf-8")

# basic lib structure
lib_dir = outdir / "lib"
screens_dir = lib_dir / "screens"
services_dir = lib_dir / "services"
models_dir = lib_dir / "models"
for d in (lib_dir, screens_dir, services_dir, models_dir):
    d.mkdir(parents=True, exist_ok=True)

# write main.dart (simple)
main_dart = textwrap.dedent("""\
import 'package:flutter/material.dart';
import 'screens/login_screen.dart';
import 'screens/invoice_list.dart';

void main() async {
  WidgetsFlutterBinding.ensureInitialized();
  runApp(const MyApp());
}

class MyApp extends StatelessWidget {
  const MyApp({super.key});
  @override
  Widget build(BuildContext context) {
    return MaterialApp(
      title: 'Converted App',
      theme: ThemeData(primarySwatch: Colors.blue),
      home: const LoginScreen(),
      routes: {
        '/invoices': (context) => const InvoiceListScreen(),
      },
    );
  }
}
""")
(lib_dir / "main.dart").write_text(main_dart, encoding="utf-8")

# db_helper.dart (same robust helper)
db_helper = textwrap.dedent("""\
import 'dart:io';
import 'package:flutter/services.dart';
import 'package:sqflite/sqflite.dart';
import 'package:path/path.dart';

class DBHelper {
  static final DBHelper _instance = DBHelper._internal();
  factory DBHelper() => _instance;
  DBHelper._internal();

  Database? _db;

  Future<Database> get db async {
    if (_db != null) return _db!;
    _db = await _initDb();
    return _db!;
  }

  Future<Database> _initDb() async {
    final databasesPath = await getDatabasesPath();
    final path = join(databasesPath, 'user.db');

    final exists = await databaseExists(path);
    if (!exists) {
      try { await Directory(dirname(path)).create(recursive: true); } catch (_) {}
      ByteData data = await rootBundle.load('assets/database/user.db');
      List<int> bytes = data.buffer.asUint8List(data.offsetInBytes, data.lengthInBytes);
      await File(path).writeAsBytes(bytes, flush: true);
    }

    return await openDatabase(path, readOnly: false);
  }

  // Add/adjust these methods to mirror your Python DB usage
  Future<Map<String, dynamic>?> login(String username, String password) async {
    final dbClient = await db;
    try {
      final res = await dbClient.query('users', where: 'username = ? AND password = ?', whereArgs: [username, password], limit: 1);
      if (res.isNotEmpty) return res.first;
    } catch (e) {}
    return null;
  }

  Future<List<Map<String, dynamic>>> getPendingInvoices({String? department}) async {
    final dbClient = await db;
    try {
      if (department == null || department.isEmpty) {
        return await dbClient.query('invoices', where: 'status = ?', whereArgs: ['pending']);
      } else {
        return await dbClient.query('invoices', where: 'status = ? AND department = ?', whereArgs: ['pending', department]);
      }
    } catch (e) { return []; }
  }

  Future<List<Map<String, dynamic>>> findInvoiceFlexible(String rawName) async {
    final dbClient = await db;
    try {
      var res = await dbClient.query('invoices', where: 'invoice_no = ?', whereArgs: [rawName]);
      if (res.isNotEmpty) return res;
      String step2 = rawName.replaceAll('-', '/');
      res = await dbClient.query('invoices', where: 'invoice_no = ?', whereArgs: [step2]);
      if (res.isNotEmpty) return res;
    } catch (e) {}
    return [];
  }

  Future<int> markInvoiceDone(String invoiceNo, {String department = 'COS'}) async {
    final dbClient = await db;
    final now = DateTime.now().toIso8601String();
    try {
      return await dbClient.update('invoices', {'status': 'done', 'department': department, 'work_end_date': now}, where: 'invoice_no = ?', whereArgs: [invoiceNo]);
    } catch (e) { return 0; }
  }

  Future<int> clearWorkEndDate(String invoiceNo) async {
    final dbClient = await db;
    try {
      return await dbClient.update('invoices', {'work_end_date': null}, where: 'invoice_no = ?', whereArgs: [invoiceNo]);
    } catch (e) { return 0; }
  }
}
""")
(lib_dir / "db_helper.dart").write_text(db_helper, encoding="utf-8")

# basic screens (login, invoice list, invoice detail)
login_screen = textwrap.dedent("""\
import 'package:flutter/material.dart';
import '../db_helper.dart';

class LoginScreen extends StatefulWidget {
  const LoginScreen({super.key});
  @override
  State<LoginScreen> createState() => _LoginScreenState();
}

class _LoginScreenState extends State<LoginScreen> {
  final _db = DBHelper();
  final _userCtrl = TextEditingController();
  final _passCtrl = TextEditingController();
  String _message = '';

  void _tryLogin() async {
    final user = _userCtrl.text.trim();
    final pass = _passCtrl.text.trim();
    if (user.isEmpty || pass.isEmpty) {
      setState(() => _message = 'Please enter both fields');
      return;
    }
    final res = await _db.login(user, pass);
    if (res != null) {
      setState(() => _message = '✅ Login Successful');
      Navigator.pushReplacementNamed(context, '/invoices');
    } else {
      setState(() => _message = '❌ Invalid credentials');
    }
  }

  @override
  Widget build(BuildContext context) {
    return Scaffold(
      appBar: AppBar(title: const Text('Login')),
      body: Padding(
        padding: const EdgeInsets.all(16.0),
        child: Column(
          children: [
            TextField(controller: _userCtrl, decoration: const InputDecoration(labelText: 'Username')),
            TextField(controller: _passCtrl, decoration: const InputDecoration(labelText: 'Password'), obscureText: true),
            const SizedBox(height: 16),
            ElevatedButton(onPressed: _tryLogin, child: const Text('Login')),
            const SizedBox(height: 12),
            Text(_message),
          ],
        ),
      ),
    );
  }
}
""")
(login_screen_path := screens_dir / "login_screen.dart")
login_screen_path.write_text(login_screen, encoding="utf-8")

invoice_list = textwrap.dedent("""\
import 'package:flutter/material.dart';
import '../db_helper.dart';
import 'invoice_detail.dart';

class InvoiceListScreen extends StatefulWidget {
  const InvoiceListScreen({super.key});
  @override
  State<InvoiceListScreen> createState() => _InvoiceListScreenState();
}

class _InvoiceListScreenState extends State<InvoiceListScreen> {
  final DBHelper _db = DBHelper();
  List<Map<String, dynamic>> _invoices = [];
  final TextEditingController _searchCtrl = TextEditingController();
  bool _loading = true;

  @override
  void initState() {
    super.initState();
    _loadInvoices();
  }

  Future<void> _loadInvoices() async {
    setState(() => _loading = true);
    final rows = await _db.getPendingInvoices();
    setState(() {
      _invoices = rows;
      _loading = false;
    });
  }

  Future<void> _search() async {
    final s = _searchCtrl.text.trim();
    if (s.isEmpty) {
      await _loadInvoices();
      return;
    }
    final rows = await _db.findInvoiceFlexible(s);
    setState(() => _invoices = rows);
  }

  @override
  Widget build(BuildContext context) {
    return Scaffold(
      appBar: AppBar(title: const Text('Pending Invoices')),
      body: Column(
        children: [
          Padding(
            padding: const EdgeInsets.all(8.0),
            child: Row(
              children: [
                Expanded(child: TextField(controller: _searchCtrl, decoration: const InputDecoration(hintText: 'Search invoice no'), onSubmitted: (_) => _search())),
                IconButton(onPressed: _search, icon: const Icon(Icons.search)),
                IconButton(onPressed: _loadInvoices, icon: const Icon(Icons.refresh)),
              ],
            ),
          ),
          if (_loading) const LinearProgressIndicator(),
          Expanded(
            child: _invoices.isEmpty ? const Center(child: Text('No invoices found')) : ListView.separated(
              itemCount: _invoices.length,
              separatorBuilder: (_, __) => const Divider(height: 1),
              itemBuilder: (context, idx) {
                final inv = _invoices[idx];
                final invNo = inv['invoice_no']?.toString() ?? '';
                final amount = inv['invoice_amount']?.toString() ?? '';
                final date = inv['invoice_date']?.toString() ?? '';
                final dept = inv['department']?.toString() ?? '';
                return ListTile(
                  title: Text(invNo),
                  subtitle: Text('Amt: $amount • Date: $date • Dept: $dept'),
                  trailing: IconButton(
                    icon: const Icon(Icons.open_in_new),
                    onPressed: () async {
                      await Navigator.push(context, MaterialPageRoute(builder: (_) => InvoiceDetailScreen(invoiceNo: invNo)));
                      await _loadInvoices();
                    },
                  ),
                );
              },
            ),
          ),
        ],
      ),
    );
  }
}
""")
(screens_dir / "invoice_list.dart").write_text(invoice_list, encoding="utf-8")

invoice_detail = textwrap.dedent("""\
import 'package:flutter/material.dart';
import '../db_helper.dart';

class InvoiceDetailScreen extends StatefulWidget {
  final String invoiceNo;
  const InvoiceDetailScreen({super.key, required this.invoiceNo});

  @override
  State<InvoiceDetailScreen> createState() => _InvoiceDetailScreenState();
}

class _InvoiceDetailScreenState extends State<InvoiceDetailScreen> {
  final DBHelper _db = DBHelper();
  Map<String, dynamic>? _invoice;
  bool _loading = true;

  @override
  void initState() {
    super.initState();
    _loadInvoice();
  }

  Future<void> _loadInvoice() async {
    setState(() => _loading = true);
    final rows = await _db.findInvoiceFlexible(widget.invoiceNo);
    setState(() {
      _invoice = rows.isNotEmpty ? rows.first : null;
      _loading = false;
    });
  }

  Future<void> _markDone() async {
    await _db.markInvoiceDone(widget.invoiceNo, department: _invoice?['department'] ?? 'COS');
    await _loadInvoice();
    ScaffoldMessenger.of(context).showSnackBar(const SnackBar(content: Text('Marked as done')));
  }

  Future<void> _clearWorkEndDate() async {
    await _db.clearWorkEndDate(widget.invoiceNo);
    await _loadInvoice();
    ScaffoldMessenger.of(context).showSnackBar(const SnackBar(content: Text('work_end_date cleared')));
  }

  @override
  Widget build(BuildContext context) {
    if (_loading) {
      return const Scaffold(body: Center(child: CircularProgressIndicator()));
    }
    if (_invoice == null) {
      return Scaffold(appBar: AppBar(title: Text(widget.invoiceNo)), body: const Center(child: Text('Invoice not found')));
    }
    final inv = _invoice!;
    return Scaffold(
      appBar: AppBar(title: Text(inv['invoice_no'] ?? 'Invoice')),
      body: Padding(
        padding: const EdgeInsets.all(12.0),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.start,
          children: [
            Text('Invoice No: ${inv['invoice_no'] ?? ''}', style: const TextStyle(fontSize: 18, fontWeight: FontWeight.bold)),
            const SizedBox(height: 8),
            Text('Amount: ${inv['invoice_amount'] ?? ''}'),
            Text('Invoice Date: ${inv['invoice_date'] ?? ''}'),
            Text('Status: ${inv['status'] ?? ''}'),
            Text('Department: ${inv['department'] ?? ''}'),
            const SizedBox(height: 16),
            Row(
              children: [
                ElevatedButton.icon(onPressed: _markDone, icon: const Icon(Icons.check), label: const Text('Mark Done')),
                const SizedBox(width: 12),
                ElevatedButton.icon(onPressed: _clearWorkEndDate, icon: const Icon(Icons.undo), label: const Text('Clear work_end_date')),
                const SizedBox(width: 12),
                ElevatedButton.icon(onPressed: () async { ScaffoldMessenger.of(context).showSnackBar(const SnackBar(content: Text('File actions not implemented'))); }, icon: const Icon(Icons.file_copy), label: const Text('File Actions')),
              ],
            ),
          ],
        ),
      ),
    );
  }
}
""")
(screens_dir / "invoice_detail.dart").write_text(invoice_detail, encoding="utf-8")

# parse python files and generate dart service stubs
py_files = list(extract_dir.rglob("*.py"))
for py in py_files:
    name = py.stem
    content = py.read_text(encoding="utf-8", errors="ignore")
    # collect top-level functions and classes (basic)
    funcs = re.findall(r"^def\\s+(\\w+)\\s*\\(([^)]*)\\):", content, flags=re.MULTILINE)
    classes = re.findall(r"^class\\s+(\\w+)[\\(:]", content, flags=re.MULTILINE)
    dart_lines = []
    dart_lines.append("// Auto-generated stub from " + str(py.name))
    dart_lines.append("// Original Python code is included below as comments for manual porting.")
    dart_lines.append("")
    # include original python as comments
    dart_lines.append("/*")
    dart_lines.extend(content.splitlines())
    dart_lines.append("*/")
    dart_lines.append("")
    # create dart stub for each function
    dart_lines.append("class %sService {" % name.capitalize())
    dart_lines.append("  %sService();\n" % name.capitalize())
    for fn, args in funcs:
        # convert args to basic dart parameters (no type inference)
        arglist = [a.strip() for a in args.split(",")] if args.strip() else []
        dart_args = ", ".join(["dynamic " + re.sub(r"=.*","",a).strip() if a and a != "self" else "" for a in arglist if a != "self"])
        dart_lines.append(f"  Future<dynamic> {fn}({dart_args}) async {{")
        dart_lines.append("    // TODO: port logic from Python (see comment above)")
        dart_lines.append("    return null;")
        dart_lines.append("  }\n")
    dart_lines.append("}\n")
    (services_dir / f"{name}_service.dart").write_text("\n".join(dart_lines), encoding="utf-8")

# copy original python source into project for reference
orig_src_dir = outdir / "python_source"
shutil.copytree(extract_dir, orig_src_dir)

# README
readme = textwrap.dedent(f"""\
Auto-generated Flutter project (Option C) scaffold.
This project was created from: {zip_path}

Location: {outdir}

How to run:
1. Install Flutter: https://flutter.dev/docs/get-started/install
2. Open this folder in VS Code or Android Studio.
3. Run: flutter pub get
4. Run: flutter run

Notes:
- The `lib/services/*.dart` files are *stubs* generated from your Python modules. They include the original Python code as a commented block and a dart function stub for every top-level `def`.
- You will need to implement the actual logic in Dart for each service function.
- The SQLite DB was copied to assets/database/user.db and will be copied into the app's writable DB folder on first run by db_helper.dart.
- I recommend opening the generated `python_source` folder to inspect the original Python code when porting logic.
""")
(outdir / "README.md").write_text(readme, encoding="utf-8")

# create zip
shutil.make_archive(str(zip_out.with_suffix('')), 'zip', outdir)
print("Created:", zip_out)
print("Size (bytes):", zip_out.stat().st_size)
