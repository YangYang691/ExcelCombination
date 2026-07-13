import os
import shutil
import zipfile
import textwrap

# === CONFIG: set this to the folder where you extracted "Travel Apps" ===
SRC_FOLDER = r"C:\Users\ngyyang\Desktop\Travel Apps"   # <<< EDIT THIS to your local path
OUT_ROOT = os.path.join(os.path.dirname(SRC_FOLDER), "converted_full_flutter")
ZIP_OUTPUT = os.path.join(os.path.dirname(SRC_FOLDER), "converted_full_flutter.zip")

# Helper to write files
def write_file(path, content):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        f.write(content)

# 1) Clean output folder
if os.path.exists(OUT_ROOT):
    shutil.rmtree(OUT_ROOT)
os.makedirs(OUT_ROOT, exist_ok=True)

# 2) Find user DB in source
found_db = None
for root, dirs, files in os.walk(SRC_FOLDER):
    for fn in files:
        if fn.lower().endswith(".db") and "user" in fn.lower():
            found_db = os.path.join(root, fn)
            break
    if found_db:
        break
# fallback: any .db
if not found_db:
    for root, dirs, files in os.walk(SRC_FOLDER):
        for fn in files:
            if fn.lower().endswith(".db"):
                found_db = os.path.join(root, fn)
                break
        if found_db:
            break

if not found_db:
    raise FileNotFoundError("No .db file (user.db) found in source folder. Please place user.db inside the project folder.")

# 3) Copy DB into assets/database
assets_db_dir = os.path.join(OUT_ROOT, "assets", "database")
os.makedirs(assets_db_dir, exist_ok=True)
shutil.copy2(found_db, os.path.join(assets_db_dir, "user.db"))

# 4) Create pubspec.yaml
pubspec = textwrap.dedent("""\
name: converted_full_flutter
description: Converted Flutter app (SQLite) from Python project
publish_to: "none"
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
write_file(os.path.join(OUT_ROOT, "pubspec.yaml"), pubspec)

# 5) Write lib files (main.dart, db_helper.dart and screens). You can modify later.
lib_dir = os.path.join(OUT_ROOT, "lib")
screens_dir = os.path.join(lib_dir, "screens")
os.makedirs(screens_dir, exist_ok=True)

# main.dart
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
write_file(os.path.join(lib_dir, "main.dart"), main_dart)

# db_helper.dart (copies DB from assets on first run and provides key methods)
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
      try {
        await Directory(dirname(path)).create(recursive: true);
      } catch (_) {}
      ByteData data = await rootBundle.load('assets/database/user.db');
      List<int> bytes = data.buffer.asUint8List(data.offsetInBytes, data.lengthInBytes);
      await File(path).writeAsBytes(bytes, flush: true);
    }

    return await openDatabase(path, readOnly: false);
  }

  Future<Map<String, dynamic>?> login(String username, String password) async {
    final dbClient = await db;
    try {
      final res = await dbClient.query('users', where: 'username = ? AND password = ?', whereArgs: [username, password], limit: 1);
      if (res.isNotEmpty) return res.first;
    } catch (e) {
      // Table may not exist or schema differs; handle downstream
    }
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
    } catch (e) {
      return [];
    }
  }

  Future<List<Map<String, dynamic>>> findInvoiceFlexible(String rawName) async {
    final dbClient = await db;
    try {
      var res = await dbClient.query('invoices', where: 'invoice_no = ?', whereArgs: [rawName]);
      if (res.isNotEmpty) return res;
      String step2 = rawName.replaceAll('-', '/');
      res = await dbClient.query('invoices', where: 'invoice_no = ?', whereArgs: [step2]);
      if (res.isNotEmpty) return res;
      // try pattern replacement for first two dashes
      int first = rawName.indexOf('-');
      if (first >= 0) {
        int second = rawName.indexOf('-', first + 1);
        if (second >= 0) {
          String s = rawName.replaceFirst('-', '/');
          s = s.replaceFirst('-', '/', s.indexOf('/')+1);
          res = await dbClient.query('invoices', where: 'invoice_no = ?', whereArgs: [s]);
          if (res.isNotEmpty) return res;
        }
      }
    } catch (e) {}
    return [];
  }

  Future<int> markInvoiceDone(String invoiceNo, {String department = 'COS'}) async {
    final dbClient = await db;
    final now = DateTime.now().toIso8601String();
    try {
      return await dbClient.update('invoices', {'status': 'done', 'department': department, 'work_end_date': now}, where: 'invoice_no = ?', whereArgs: [invoiceNo]);
    } catch (e) {
      return 0;
    }
  }

  Future<int> clearWorkEndDate(String invoiceNo) async {
    final dbClient = await db;
    try {
      return await dbClient.update('invoices', {'work_end_date': null}, where: 'invoice_no = ?', whereArgs: [invoiceNo]);
    } catch (e) {
      return 0;
    }
  }
}
""")
write_file(os.path.join(lib_dir, "db_helper.dart"), db_helper)

# login_screen.dart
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
write_file(os.path.join(screens_dir, "login_screen.dart"), login_screen)

# invoice_list.dart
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
write_file(os.path.join(screens_dir, "invoice_list.dart"), invoice_list)

# invoice_detail.dart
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
write_file(os.path.join(screens_dir, "invoice_detail.dart"), invoice_detail)

# README
readme = textwrap.dedent(f"""\
Converted Flutter + SQLite project generated from your uploaded Python project.
Location: {OUT_ROOT}

How to run:
1. Install Flutter SDK and set up environment: https://flutter.dev/docs/get-started/install
2. Open this folder in VS Code or Android Studio.
3. Run: flutter pub get
4. Run the app: flutter run (select device/emulator)

Notes:
- The original 'user.db' was copied into assets/database/user.db and will be copied into the app's local databases on first run.
- db_helper.dart uses table names like 'users' and 'invoices'. If your DB uses different names, update db_helper.dart accordingly.
""")
write_file(os.path.join(OUT_ROOT, "README.md"), readme)

# 6) Zip the final project
if os.path.exists(ZIP_OUTPUT):
    os.remove(ZIP_OUTPUT)
shutil.make_archive(ZIP_OUTPUT.replace(".zip",""), "zip", OUT_ROOT)

print("Done. Created zip:", ZIP_OUTPUT)
