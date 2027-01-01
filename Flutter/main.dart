import 'dart:collection';
import 'package:flutter/material.dart';
import 'package:flutter/services.dart';
import 'package:flutter_inappwebview/flutter_inappwebview.dart';
void main() {
  WidgetsFlutterBinding.ensureInitialized();
  runApp(const MaterialApp(
    debugShowCheckedModeBanner: false,
    home: MoonAppScreen(),
  ));
}
class MoonAppScreen extends StatefulWidget {
  const MoonAppScreen({super.key});
  @override
  State<MoonAppScreen> createState() => _MoonAppScreenState();
}
class _MoonAppScreenState extends State<MoonAppScreen> {
  InAppWebViewController? webViewController;      // single tab for all 
  // int _currentIndex = 0; // when proven, trial 3 tabs: 0 = Moon App, 1 = Charts, 2 = Tables
  // InAppWebViewController? _moonController;
  // InAppWebViewController? _chartsController;
  // InAppWebViewController? _tablesController;
  // Future<void> _openInSheetTab(WebUri uri) async {
  //   if (uri.toString().contains("viewport=focussed")) {
  //     setState(() => _currentIndex = 1);
  //     await _chartsController?.loadUrl(urlRequest: URLRequest(url: uri));
  //   } else {
  //     setState(() => _currentIndex = 2);
  //     await _tablesController?.loadUrl(urlRequest: URLRequest(url: uri));
  //   }
  // }
  final String appUrl =    // exact deployed CHArT5k Moon Web App URL
      "https://script.google.com/macros/s/AKfycbzGA2ARs2d8ON4xfIOKTMY5WFqE5oyNz5XLhEB_LeIzqj3mKNJdj2P84upsypi6hf96/exec";
  void _showAboutDialog() {
    showAboutDialog(
      context: context,
      applicationName: "CHArT5k",
      applicationVersion: "Version 1.0",
      applicationIcon: ClipRRect(
        borderRadius: BorderRadius.circular(12),
        child: Image.asset(
          "assets/chart5k.png",
          width: 56,
          height: 56,
          fit: BoxFit.cover,
        ),
      ),
      children: const [
        Text(
          "Personalised parkrun progress, peer comparisons, and recent results navigator.",
        ),
      ],
    );
  }
  @override
  Widget build(BuildContext context) {
    return PopScope(
      canPop: false,
      onPopInvokedWithResult: (didPop, result) async {
        if (didPop) return;
        if (webViewController != null && await webViewController!.canGoBack()) {
          await webViewController!.goBack();
        } else {     // matches moveTaskToBack(true) when at the Moon App home screen
          SystemNavigator.pop();
        }
      },
      child: Scaffold(
        floatingActionButton: FloatingActionButton.small(
          onPressed: _showAboutDialog,
          tooltip: "About CHArT5k",
          backgroundColor: Colors.amber.shade600.withValues(alpha: 0.9),
          foregroundColor: Colors.black87,
          child: const Icon(Icons.info_outline),
        ),
        body: SafeArea(
          child: InAppWebView(
            initialUrlRequest: URLRequest(url: WebUri(appUrl)),
            initialUserScripts: UnmodifiableListView<UserScript>([
              UserScript(    // Hide the Google Apps Script warning bar on being a Web-based App on every load
                source: """
                  (function() {
                    const style = document.createElement('style');
                    style.textContent = '#warning, .warning-bar { display: none !important; height: 0 !important; }';
                    (document.head || document.documentElement).appendChild(style);
                  })();
                """,
                injectionTime: UserScriptInjectionTime.AT_DOCUMENT_START,
                forMainFrameOnly: true,
              ),
            ]),
            initialSettings: InAppWebViewSettings(
              javaScriptEnabled: true,
              domStorageEnabled: true,
              thirdPartyCookiesEnabled: true,
              useWideViewPort: true,    // Preserves pinch-to-zoom & wide viewport for reading SS tables/charts
              loadWithOverviewMode: true,
              supportZoom: true,
              builtInZoomControls: true,
              displayZoomControls: false,
              supportMultipleWindows: true,  // Catches target="_blank" links from your Moon App
              javaScriptCanOpenWindowsAutomatically: true,
              useShouldOverrideUrlLoading: true,
              userAgent:  // ensure full Google SS web viewer (gid= & range=) instead of native Sheets app prompt
                  "Mozilla/5.0 (Linux; Android 13) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
            ),
            onWebViewCreated: (controller) {
              webViewController = controller;
            },
            shouldOverrideUrlLoading: (controller,navigationAction) async {
              final uri = navigationAction.request.url;  // keep ALL navigation in-app (not sSheets app)...
              if (uri == null) return NavigationActionPolicy.ALLOW;
              if (uri.scheme == "mailto") {              // ...nor Outlook
                final emailAddress = uri.path;
                if (emailAddress.isNotEmpty && mounted) {
                  await Clipboard.setData(ClipboardData(text: emailAddress));
                  ScaffoldMessenger.of(context).showSnackBar(
                    SnackBar(
                      content: Text("Email copied to clipboard: $emailAddress"),
                      duration: const Duration(seconds: 3),
                    ),
                  );
                }
                return NavigationActionPolicy.CANCEL;
              }
                return NavigationActionPolicy.CANCEL;
              }
              if (uri.scheme != "http" && uri.scheme != "https") {
                return NavigationActionPolicy.CANCEL;
              }
              // if (controller == _moonController && uri.toString().contains("spreadsheets")) {
              //   await _openInSheetTab(uri);
              //   return NavigationActionPolicy.CANCEL;
              // }  ... so, assume single tab initially
              return NavigationActionPolicy.ALLOW;    
            },
            onCreateWindow: (controller,createWindowAction) async {
              final uri = createWindowAction.request.url;
              if (uri != null) {
                await controller.loadUrl(urlRequest: URLRequest(url: uri));    // use same tab for all initially
                // await _openInSheetTab(uri);    // use different tabs fo the moon app, charts & tables 
              }
              return false;
            },
          ),
        ),
      ),
    );
  }
}
