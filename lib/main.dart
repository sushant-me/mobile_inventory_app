// ignore_for_file: depend_on_referenced_packages, use_build_context_synchronously

import 'dart:convert';
import 'dart:io';
import 'package:flutter/material.dart';
import 'package:flutter/services.dart';
import 'package:mobile_scanner/mobile_scanner.dart';
import 'package:excel/excel.dart' hide Border;
import 'package:path_provider/path_provider.dart';
import 'package:share_plus/share_plus.dart';
import 'package:permission_handler/permission_handler.dart';
import 'package:shared_preferences/shared_preferences.dart';
import 'package:intl/intl.dart';
import 'package:pdf/pdf.dart';
import 'package:pdf/widgets.dart' as pw;
import 'package:printing/printing.dart';

void main() {
  runApp(
    const MaterialApp(
      debugShowCheckedModeBanner: false,
      title: 'Avatar Inventory Management',
      home: InventoryApp(),
    ),
  );
}

// ============================================================================
// 1. DATA MODEL
// ============================================================================
class InventoryEntry {
  String serialNumber;
  String modelName;
  String supplier;
  String billNumber;
  String participant;
  int quantity;
  DateTime scannedAt;

  InventoryEntry({
    required this.serialNumber,
    required this.modelName,
    required this.supplier,
    required this.billNumber,
    required this.participant,
    required this.quantity,
    required this.scannedAt,
  });

  Map<String, dynamic> toJson() => {
        'serialNumber': serialNumber,
        'modelName': modelName,
        'supplier': supplier,
        'billNumber': billNumber,
        'participant': participant,
        'quantity': quantity,
        'scannedAt': scannedAt.toIso8601String(),
      };

  factory InventoryEntry.fromJson(Map<String, dynamic> json) => InventoryEntry(
        serialNumber: json['serialNumber'],
        modelName: json['modelName'],
        supplier: json['supplier'] ?? '',
        billNumber: json['billNumber'] ?? '',
        participant: json['participant'] ?? '',
        quantity: json['quantity'] ?? 1,
        scannedAt: DateTime.parse(json['scannedAt']),
      );
}

// ============================================================================
// 2. MAIN APPLICATION SCREEN
// ============================================================================
class InventoryApp extends StatefulWidget {
  const InventoryApp({super.key});

  @override
  State<InventoryApp> createState() => _InventoryAppState();
}

class _InventoryAppState extends State<InventoryApp> {
  List<InventoryEntry> allItems = [];
  List<InventoryEntry> filteredItems = [];
  TextEditingController searchController = TextEditingController();
  bool isSearching = false;

  @override
  void initState() {
    super.initState();
    _loadData();
    _checkPermissions();
  }

  // --- STORAGE ---
  Future<void> _loadData() async {
    final prefs = await SharedPreferences.getInstance();
    final String? data = prefs.getString('avatar_inventory_v1');
    if (data != null) {
      final List<dynamic> jsonList = jsonDecode(data);
      setState(() {
        allItems = jsonList.map((e) => InventoryEntry.fromJson(e)).toList();
        filteredItems = allItems;
      });
    }
  }

  Future<void> _saveData() async {
    final prefs = await SharedPreferences.getInstance();
    final String data = jsonEncode(allItems.map((e) => e.toJson()).toList());
    await prefs.setString('avatar_inventory_v1', data);
  }

  Future<void> _checkPermissions() async {
    await [Permission.camera, Permission.storage].request();
  }

  // --- ACTIONS ---
  void _clearAllItems() {
    showDialog(
      context: context,
      builder: (ctx) => AlertDialog(
        title: const Text("Reset Database?"),
        content: const Text("This will delete all Avatar Inventory records."),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx), child: const Text("Cancel")),
          ElevatedButton(
            style: ElevatedButton.styleFrom(backgroundColor: Colors.red),
            onPressed: () {
              setState(() {
                allItems.clear();
                filteredItems.clear();
              });
              _saveData();
              Navigator.pop(ctx);
            },
            child:
                const Text("Wipe Data", style: TextStyle(color: Colors.white)),
          ),
        ],
      ),
    );
  }

  void _deleteItem(int index) {
    setState(() {
      InventoryEntry item = filteredItems[index];
      allItems.remove(item);
      filteredItems = allItems;
    });
    _saveData();
  }

  void _runSearch(String query) {
    if (query.isEmpty) {
      setState(() {
        filteredItems = allItems;
        isSearching = false;
      });
      return;
    }
    setState(() {
      isSearching = true;
      filteredItems = allItems
          .where((item) =>
              item.serialNumber.toLowerCase().contains(query.toLowerCase()) ||
              item.modelName.toLowerCase().contains(query.toLowerCase()) ||
              item.supplier.toLowerCase().contains(query.toLowerCase()))
          .toList();
    });
  }

  // --- EXPORT TO EXCEL ---
  Future<void> exportToExcel() async {
    if (allItems.isEmpty) {
      ScaffoldMessenger.of(context).showSnackBar(
          const SnackBar(content: Text("No inventory to export.")));
      return;
    }
    var excel = Excel.createExcel();
    Sheet sheet = excel['Avatar_Inventory'];

    CellStyle headStyle = CellStyle(
      fontFamily: getFontFamily(FontFamily.Arial),
      bold: true,
      backgroundColorHex: ExcelColor.blueGrey200,
      horizontalAlign: HorizontalAlign.Center,
    );

    var headers = [
      '#',
      'Serial No',
      'Model',
      'Supplier',
      'Bill No',
      'Participant',
      'Qty',
      'Date'
    ];
    for (int i = 0; i < headers.length; i++) {
      var cell =
          sheet.cell(CellIndex.indexByColumnRow(columnIndex: i, rowIndex: 0));
      cell.value = TextCellValue(headers[i]);
      cell.cellStyle = headStyle;
    }

    for (int i = 0; i < filteredItems.length; i++) {
      var item = filteredItems[i];
      sheet.appendRow([
        IntCellValue(i + 1),
        TextCellValue(item.serialNumber),
        TextCellValue(item.modelName),
        TextCellValue(item.supplier),
        TextCellValue(item.billNumber),
        TextCellValue(item.participant),
        IntCellValue(item.quantity),
        TextCellValue(DateFormat('yyyy-MM-dd HH:mm').format(item.scannedAt)),
      ]);
    }

    final directory = await getTemporaryDirectory();
    final path =
        "${directory.path}/Avatar_Inventory_${DateTime.now().millisecondsSinceEpoch}.xlsx";
    final File file = File(path);
    final List<int>? fileBytes = excel.save();

    if (fileBytes != null) {
      await file.writeAsBytes(fileBytes);
      await Share.shareXFiles([XFile(path)], text: 'Avatar Inventory Report');
      _showPostExportDialog();
    }
  }

  Future<void> _showPostExportDialog() async {
    await Future.delayed(const Duration(milliseconds: 600));
    showDialog(
      context: context,
      builder: (ctx) => AlertDialog(
        title: const Text("Export Complete"),
        content: const Text("Clear list for next batch?"),
        actions: [
          TextButton(
              onPressed: () => Navigator.pop(ctx),
              child: const Text("Keep Data")),
          ElevatedButton(
            style: ElevatedButton.styleFrom(backgroundColor: Colors.red),
            onPressed: () {
              setState(() {
                allItems.clear();
                filteredItems.clear();
              });
              _saveData();
              Navigator.pop(ctx);
            },
            child:
                const Text("Clear List", style: TextStyle(color: Colors.white)),
          ),
        ],
      ),
    );
  }

  // --- UI BUILDER ---
  @override
  Widget build(BuildContext context) {
    return Scaffold(
      backgroundColor: Colors.grey[100],
      appBar: AppBar(
        elevation: 0,
        backgroundColor: const Color(0xFF1E3A8A), // Avatar Blue
        title: isSearching
            ? TextField(
                controller: searchController,
                style: const TextStyle(color: Colors.white),
                decoration: const InputDecoration(
                    hintText: "Search...",
                    hintStyle: TextStyle(color: Colors.white54),
                    border: InputBorder.none),
                onChanged: _runSearch,
              )
            : const Text("Avatar Inventory",
                style: TextStyle(
                    color: Colors.white, fontWeight: FontWeight.bold)),
        actions: [
          IconButton(
            icon: Icon(isSearching ? Icons.close : Icons.search,
                color: Colors.white),
            onPressed: () => setState(() {
              isSearching = !isSearching;
              if (!isSearching) {
                searchController.clear();
                _runSearch("");
              }
            }),
          ),
          IconButton(
              icon: const Icon(Icons.download, color: Colors.white),
              onPressed: exportToExcel),
          IconButton(
              icon: const Icon(Icons.delete_sweep, color: Colors.redAccent),
              onPressed: _clearAllItems),
        ],
      ),
      body: Column(
        children: [
          Container(
            padding: const EdgeInsets.all(16),
            color: const Color(0xFF1E3A8A),
            child: Row(
              mainAxisAlignment: MainAxisAlignment.spaceAround,
              children: [
                _buildStat("Count", "${allItems.length}"),
                _buildStat("Total Qty",
                    "${allItems.fold(0, (sum, i) => sum + i.quantity)}"),
                _buildStat(
                    "Last",
                    allItems.isNotEmpty
                        ? DateFormat('HH:mm').format(allItems.first.scannedAt)
                        : "--:--"),
              ],
            ),
          ),
          Expanded(
            child: filteredItems.isEmpty
                ? const Center(
                    child: Text("Ready to Scan",
                        style: TextStyle(color: Colors.grey)))
                : ListView.builder(
                    padding: const EdgeInsets.all(8),
                    itemCount: filteredItems.length,
                    itemBuilder: (context, index) {
                      final item = filteredItems[index];
                      return Card(
                        elevation: 2,
                        child: ExpansionTile(
                          leading: CircleAvatar(
                              backgroundColor: Colors.blue.shade50,
                              child: Text("${filteredItems.length - index}")),
                          title: Text(item.modelName,
                              style:
                                  const TextStyle(fontWeight: FontWeight.bold)),
                          subtitle: Text("SN: ${item.serialNumber}"),
                          children: [
                            Padding(
                              padding: const EdgeInsets.all(16),
                              child: Column(children: [
                                _row("Supplier", item.supplier),
                                _row("Bill No", item.billNumber),
                                _row("User", item.participant),
                                _row("Qty", item.quantity.toString()),
                                Align(
                                  alignment: Alignment.centerRight,
                                  child: TextButton.icon(
                                    icon: const Icon(Icons.delete,
                                        size: 16, color: Colors.red),
                                    label: const Text("Remove",
                                        style: TextStyle(color: Colors.red)),
                                    onPressed: () => _deleteItem(index),
                                  ),
                                )
                              ]),
                            )
                          ],
                        ),
                      );
                    },
                  ),
          ),
        ],
      ),
      floatingActionButton: FloatingActionButton.extended(
        backgroundColor: const Color(0xFF1E3A8A),
        icon: const Icon(Icons.qr_code_scanner, color: Colors.white),
        label: const Text("SCAN",
            style: TextStyle(color: Colors.white, fontWeight: FontWeight.bold)),
        onPressed: () async {
          final result = await Navigator.push(context,
              MaterialPageRoute(builder: (context) => const AvatarScanner()));
          if (result != null) _showEntryDialog(result);
        },
      ),
    );
  }

  Widget _buildStat(String label, String value) => Column(children: [
        Text(value,
            style: const TextStyle(
                color: Colors.white,
                fontSize: 20,
                fontWeight: FontWeight.bold)),
        Text(label,
            style: const TextStyle(color: Colors.white70, fontSize: 12)),
      ]);

  Widget _row(String l, String v) => Padding(
        padding: const EdgeInsets.symmetric(vertical: 4),
        child:
            Row(mainAxisAlignment: MainAxisAlignment.spaceBetween, children: [
          Text(l, style: const TextStyle(color: Colors.grey)),
          Text(v, style: const TextStyle(fontWeight: FontWeight.bold))
        ]),
      );

  void _showEntryDialog(String serial) {
    if (allItems.any((e) => e.serialNumber == serial)) {
      ScaffoldMessenger.of(context).showSnackBar(const SnackBar(
          content: Text("⚠️ Already Scanned!"),
          backgroundColor: Colors.orange));
    }
    final modelCtrl = TextEditingController();
    final suppCtrl = TextEditingController();
    final billCtrl = TextEditingController();
    final userCtrl = TextEditingController();
    final qtyCtrl = TextEditingController(text: "1");
    final last = allItems.isNotEmpty ? allItems.first : null;

    showModalBottomSheet(
      context: context,
      isScrollControlled: true,
      builder: (ctx) => Padding(
        padding: EdgeInsets.only(
            bottom: MediaQuery.of(ctx).viewInsets.bottom,
            top: 15,
            left: 15,
            right: 15),
        child: SingleChildScrollView(
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.start,
            mainAxisSize: MainAxisSize.min,
            children: [
              const Text("New Entry",
                  style: TextStyle(fontSize: 20, fontWeight: FontWeight.bold)),
              const SizedBox(height: 10),
              Container(
                  width: double.infinity,
                  padding: const EdgeInsets.all(10),
                  color: Colors.blue.shade50,
                  child: Text(serial,
                      style: const TextStyle(
                          fontWeight: FontWeight.bold, fontSize: 16))),
              const SizedBox(height: 10),
              if (last != null)
                SizedBox(
                    width: double.infinity,
                    child: OutlinedButton(
                        onPressed: () {
                          modelCtrl.text = last.modelName;
                          suppCtrl.text = last.supplier;
                          billCtrl.text = last.billNumber;
                          userCtrl.text = last.participant;
                        },
                        child: Text("Copy from ${last.modelName}"))),
              const SizedBox(height: 10),
              TextField(
                  controller: modelCtrl,
                  decoration: const InputDecoration(
                      labelText: "Model", border: OutlineInputBorder())),
              const SizedBox(height: 10),
              Row(children: [
                Expanded(
                    child: TextField(
                        controller: suppCtrl,
                        decoration: const InputDecoration(
                            labelText: "Supplier",
                            border: OutlineInputBorder()))),
                const SizedBox(width: 10),
                Expanded(
                    child: TextField(
                        controller: billCtrl,
                        decoration: const InputDecoration(
                            labelText: "Bill No",
                            border: OutlineInputBorder())))
              ]),
              const SizedBox(height: 10),
              Row(children: [
                Expanded(
                    flex: 2,
                    child: TextField(
                        controller: userCtrl,
                        decoration: const InputDecoration(
                            labelText: "Participant",
                            border: OutlineInputBorder()))),
                const SizedBox(width: 10),
                Expanded(
                    child: TextField(
                        controller: qtyCtrl,
                        keyboardType: TextInputType.number,
                        decoration: const InputDecoration(
                            labelText: "Qty", border: OutlineInputBorder())))
              ]),
              const SizedBox(height: 20),
              SizedBox(
                  width: double.infinity,
                  height: 50,
                  child: ElevatedButton(
                      style: ElevatedButton.styleFrom(
                          backgroundColor: const Color(0xFF1E3A8A)),
                      onPressed: () {
                        if (modelCtrl.text.isEmpty) return;
                        final newItem = InventoryEntry(
                            serialNumber: serial,
                            modelName: modelCtrl.text,
                            supplier: suppCtrl.text,
                            billNumber: billCtrl.text,
                            participant: userCtrl.text,
                            quantity: int.tryParse(qtyCtrl.text) ?? 1,
                            scannedAt: DateTime.now());
                        setState(() {
                          allItems.insert(0, newItem);
                          filteredItems = allItems;
                        });
                        _saveData();
                        Navigator.pop(ctx);
                      },
                      child: const Text("SAVE",
                          style: TextStyle(color: Colors.white)))),
              const SizedBox(height: 20),
            ],
          ),
        ),
      ),
    );
  }
}

// ============================================================================
// 3. AVATAR SCANNER (With Advanced GS1-128 Logic)
// ============================================================================
class AvatarScanner extends StatefulWidget {
  const AvatarScanner({super.key});
  @override
  State<AvatarScanner> createState() => _AvatarScannerState();
}

class _AvatarScannerState extends State<AvatarScanner> {
  bool _isLocked = false;
  final MobileScannerController controller = MobileScannerController(
    detectionSpeed: DetectionSpeed.normal,
    formats: [
      BarcodeFormat.qrCode,
      BarcodeFormat.dataMatrix,
      BarcodeFormat.code128
    ],
    returnImage: false,
  );

  @override
  void dispose() {
    controller.dispose();
    super.dispose();
  }

  // --- SMART PARSER ---
  String _parseGS1(String raw) {
    // 1. Clean Invisible Characters (Group Separators)
    // Common separators: \u001d (ASCII 29), _x001d_ (Excel representation), ]C1 (AIM Identifier)
    String clean = raw.replaceAll(RegExp(r'[\u001d\u001e]'),
        '|'); // Replace GS with pipe for easy parsing
    clean = clean.replaceAll('_x001d_', '|');
    clean = clean.replaceAll(']C1', '');

    // 2. Check for GS1 Structure (01...21...)
    // Pattern: 01 (GTIN 14 digits) + 21 (Serial Variable Length)
    if (clean.startsWith('01') && clean.length > 18) {
      // The first 14 chars after 01 are the GTIN.
      // Index 0-1: "01"
      // Index 2-15: GTIN (14 chars)
      // Index 16: Should be next AI.

      String remainder = clean.substring(16);

      // Check if next AI is "21" (Serial)
      if (remainder.startsWith('21')) {
        // Serial starts after '21'
        String serialPart = remainder.substring(2);

        // Stop at next separator '|' or end of string
        int pipeIndex = serialPart.indexOf('|');
        if (pipeIndex != -1) {
          return serialPart.substring(0, pipeIndex);
        } else {
          return serialPart; // No more fields, return all
        }
      }
    }

    // 3. Fallback: Standard S/N Prefixes
    String upper = raw.toUpperCase();
    if (upper.contains("S/N:"))
      return raw.split(RegExp(r'S/N:', caseSensitive: false)).last.trim();
    if (upper.contains("SN:"))
      return raw.split(RegExp(r'SN:', caseSensitive: false)).last.trim();
    if (upper.startsWith("SN")) return raw.substring(2).trim();

    // 4. Fallback: Return raw if no patterns match
    return raw;
  }

  void _onDetect(BarcodeCapture capture) {
    if (_isLocked) return;
    final List<Barcode> codes = capture.barcodes;
    if (codes.isEmpty) return;

    // Filter junk
    final valid = codes.where((c) {
      String t = c.rawValue ?? "";
      return !t.startsWith("http") && t.length > 3;
    }).toList();

    if (valid.isEmpty) return;

    // Pick best match (Center of screen priority)
    final Size size = MediaQuery.of(context).size;
    valid.sort((a, b) {
      Offset cA = _center(a.corners);
      Offset cB = _center(b.corners);
      return (cA.dy - size.height / 2)
          .abs()
          .compareTo((cB.dy - size.height / 2).abs());
    });

    String rawData = valid.first.rawValue ?? "";
    String finalSerial = _parseGS1(rawData); // RUN THE CLEANER

    setState(() {
      _isLocked = true;
    });
    HapticFeedback.heavyImpact();
    controller.stop();
    Navigator.pop(context, finalSerial);
  }

  Offset _center(List<Offset>? c) {
    if (c == null || c.isEmpty) return Offset.zero;
    double x = 0, y = 0;
    for (var p in c) {
      x += p.dx;
      y += p.dy;
    }
    return Offset(x / c.length, y / c.length);
  }

  @override
  Widget build(BuildContext context) {
    return Scaffold(
      backgroundColor: Colors.black,
      body: Stack(
        children: [
          MobileScanner(controller: controller, onDetect: _onDetect),
          Center(
            child: Container(
              width: 280,
              height: 120,
              decoration: BoxDecoration(
                border: Border.all(
                    color: _isLocked ? Colors.green : Colors.blueAccent,
                    width: 3),
                borderRadius: BorderRadius.circular(12),
                boxShadow: [
                  BoxShadow(
                      color: Colors.black.withOpacity(0.5),
                      blurRadius: 0,
                      spreadRadius: 999)
                ],
              ),
              child: Center(
                  child: _isLocked
                      ? const Icon(Icons.check, size: 50, color: Colors.green)
                      : Container(width: 8, height: 8, color: Colors.red)),
            ),
          ),
          Positioned(
              bottom: 50,
              left: 0,
              right: 0,
              child:
                  Row(mainAxisAlignment: MainAxisAlignment.center, children: [
                IconButton(
                    icon: const Icon(Icons.flash_on,
                        color: Colors.white, size: 30),
                    onPressed: () => controller.toggleTorch()),
                const SizedBox(width: 40),
                IconButton(
                    icon:
                        const Icon(Icons.close, color: Colors.white, size: 30),
                    onPressed: () => Navigator.pop(context)),
              ])),
          const Positioned(
              top: 60,
              left: 0,
              right: 0,
              child: Text("Avatar Scanner Active",
                  textAlign: TextAlign.center,
                  style: TextStyle(
                      color: Colors.white,
                      fontSize: 18,
                      fontWeight: FontWeight.bold))),
        ],
      ),
    );
  }
}
