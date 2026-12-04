package com.fu.fm

import android.Manifest
import android.annotation.SuppressLint
import android.app.Activity
import android.app.DownloadManager
import android.content.ClipboardManager
import android.content.Context
import android.content.Intent
import android.content.pm.ActivityInfo
import android.content.pm.PackageManager
import android.graphics.Bitmap
import android.net.Uri
import android.os.Environment
import android.os.Handler
import android.os.Looper
import android.view.View
import android.view.ViewGroup
import android.webkit.*
import android.widget.FrameLayout
import android.widget.Toast
import androidx.activity.compose.BackHandler
import androidx.activity.compose.rememberLauncherForActivityResult
import androidx.activity.result.contract.ActivityResultContracts
import androidx.compose.foundation.background
import androidx.compose.foundation.clickable
import androidx.compose.foundation.layout.*
import androidx.compose.foundation.lazy.LazyColumn
import androidx.compose.foundation.lazy.items
import androidx.compose.foundation.rememberScrollState
import androidx.compose.foundation.shape.RoundedCornerShape
import androidx.compose.foundation.text.KeyboardActions
import androidx.compose.foundation.text.KeyboardOptions
import androidx.compose.foundation.verticalScroll
import androidx.compose.material.icons.Icons
import androidx.compose.material.icons.filled.*
import androidx.compose.material3.*
import androidx.compose.runtime.*
import androidx.compose.ui.Alignment
import androidx.compose.ui.Modifier
import androidx.compose.ui.focus.onFocusChanged
import androidx.compose.ui.graphics.Color
import androidx.compose.ui.graphics.vector.ImageVector
import androidx.compose.ui.platform.LocalContext
import androidx.compose.ui.platform.LocalFocusManager
import androidx.compose.ui.text.TextStyle
import androidx.compose.ui.text.input.ImeAction
import androidx.compose.ui.text.style.TextOverflow
import androidx.compose.ui.unit.dp
import androidx.compose.ui.unit.sp
import androidx.compose.ui.viewinterop.AndroidView
import androidx.core.content.ContextCompat
import java.io.ByteArrayInputStream
import java.net.URLEncoder

/** Ad / tracker domains (suffix match). */
private val AD_HOSTS = setOf(
    "doubleclick.net", "googlesyndication.com", "googleadservices.com", "google-analytics.com",
    "googletagservices.com", "googletagmanager.com", "adservice.google.com", "pagead2.googlesyndication.com",
    "adnxs.com", "taboola.com", "outbrain.com", "criteo.com", "criteo.net", "amazon-adsystem.com",
    "popads.net", "popcash.net", "propellerads.com", "adsterra.com", "exoclick.com", "exosrv.com",
    "juicyads.com", "trafficjunky.net", "adcash.com", "mgid.com", "revcontent.com", "zedo.com",
    "media.net", "adform.net", "rubiconproject.com", "pubmatic.com", "openx.net", "casalemedia.com",
    "smartadserver.com", "moatads.com", "scorecardresearch.com", "quantserve.com", "yieldmo.com",
    "adcolony.com", "applovin.com", "unityads.unity3d.com", "inmobi.com", "startappservice.com",
    "onclickads.net", "onclkds.com", "hilltopads.net", "clickadu.com", "admaven.com", "a-ads.com",
    "bidvertiser.com", "infolinks.com", "yllix.com", "adskeeper.co.uk", "ad.doubleclick.net",
    "facebook.net", "connect.facebook.net", "ads.yahoo.com", "advertising.com", "serving-sys.com"
)

private val MEDIA_EXT = setOf("mp4", "webm", "mkv", "mov", "3gp", "m4v", "mp3", "m4a", "aac", "ogg", "wav", "opus", "flac")

/** Sites that work better (or only) in desktop mode inside a browser. */
private val DESKTOP_HOSTS = listOf("meet.google.com", "zoom.us", "teams.microsoft.com", "teams.live.com")

private fun isAd(url: Uri): Boolean {
    var h = url.host?.lowercase() ?: return false
    val path = url.path ?: ""
    if ((h.endsWith("youtube.com")) &&
        (path.startsWith("/pagead") || path.startsWith("/api/stats/ads") || path.startsWith("/ptracking") || path.startsWith("/get_midroll"))
    ) return true
    while (true) {
        if (h in AD_HOSTS) return true
        val i = h.indexOf('.')
        if (i < 0) return false
        h = h.substring(i + 1)
    }
}

/** Skips / removes YouTube ads (video + banners). Safe to inject repeatedly. */
private const val YT_ADBLOCK_JS = """
(function(){
 if(window.__fuab)return;window.__fuab=1;var muted=false;
 setInterval(function(){try{
  var ad=document.querySelector('.ad-showing,.ad-interrupting');var v=document.querySelector('video');
  if(ad&&v){if(!v.muted){v.muted=true;muted=true;}v.playbackRate=16;if(isFinite(v.duration))v.currentTime=v.duration;}
  else if(v&&muted){v.muted=false;v.playbackRate=1;muted=false;}
  document.querySelectorAll('.ytp-ad-skip-button,.ytp-ad-skip-button-modern,.ytp-skip-ad-button,.ytp-ad-skip-button-container button').forEach(function(b){b.click();});
  document.querySelectorAll('ytm-promoted-sparkles-web-renderer,ytm-companion-ad-renderer,ad-slot-renderer,ytd-ad-slot-renderer,ytm-promoted-video-renderer,ytd-promoted-sparkles-web-renderer,ytd-banner-promo-renderer,ytm-mealbar-promo-renderer,.ytp-ad-overlay-container,#masthead-ad,ytd-in-feed-ad-layout-renderer,ytm-in-feed-ad-layout-renderer').forEach(function(e){e.remove();});
 }catch(e){}},400);
})();
"""

fun toUrl(text: String, youtube: Boolean = false): String {
    val t = text.trim()
    val q = URLEncoder.encode(t, "UTF-8")
    if (youtube) return "https://m.youtube.com/results?search_query=$q"
    return when {
        t.startsWith("http://") || t.startsWith("https://") -> t
        !t.contains(' ') && t.contains('.') -> "https://$t"
        else -> "https://www.google.com/search?q=$q"
    }
}

/** Zoom "join" links -> Zoom web client, taake app khule baghair browser mai hi class join ho. */
private fun fixUrl(url: String): String {
    val m = Regex("^https?://([\\w-]+\\.)?zoom\\.us/(j|s)/(\\d+)(\\?.*)?$").find(url) ?: return url
    return "https://${m.groupValues[1]}zoom.us/wc/join/${m.groupValues[3]}${m.groupValues[4]}"
}

private fun needsDesktop(url: String): Boolean {
    val h = Uri.parse(url).host?.lowercase() ?: return false
    return DESKTOP_HOSTS.any { h == it || h.endsWith(".$it") }
}

fun webDownload(ctx: Context, url: String, ua: String?, contentDisposition: String?, mime: String?) {
    val u = Uri.parse(url)
    if (u.scheme != "http" && u.scheme != "https") {
        Toast.makeText(ctx, "Ye link seedha download nahi ho sakta", Toast.LENGTH_SHORT).show()
        return
    }
    try {
        val name = URLUtil.guessFileName(url, contentDisposition, mime)
        val r = DownloadManager.Request(u)
            .setTitle(name)
            .setNotificationVisibility(DownloadManager.Request.VISIBILITY_VISIBLE_NOTIFY_COMPLETED)
            .setDestinationInExternalPublicDir(Environment.DIRECTORY_DOWNLOADS, "FU/$name")
        CookieManager.getInstance().getCookie(url)?.let { r.addRequestHeader("Cookie", it) }
        ua?.let { r.addRequestHeader("User-Agent", it) }
        if (!mime.isNullOrBlank()) r.setMimeType(mime)
        (ctx.getSystemService(Context.DOWNLOAD_SERVICE) as DownloadManager).enqueue(r)
        Toast.makeText(ctx, "Download shuru: $name (Download/FU)", Toast.LENGTH_SHORT).show()
    } catch (e: Exception) {
        Toast.makeText(ctx, "Download fail: ${e.message}", Toast.LENGTH_SHORT).show()
    }
}

class WebState {
    var view: WebView? = null
    var pending: String? = null
    var url by mutableStateOf("")
    var title by mutableStateOf("")
    var progress by mutableIntStateOf(100)
    var home by mutableStateOf(true)
    var desktop by mutableStateOf(false)
    var adblock by mutableStateOf(true)
    var blocked by mutableIntStateOf(0)
    val media = mutableStateListOf<String>()
    var custom by mutableStateOf<View?>(null)
    var customCb: WebChromeClient.CustomViewCallback? = null

    var onPerm: ((PermissionRequest) -> Unit)? = null
    var onFile: ((ValueCallback<Array<Uri>>, WebChromeClient.FileChooserParams) -> Boolean)? = null
    var onLong: ((String) -> Unit)? = null

    private val main = Handler(Looper.getMainLooper())
    private var mobileUa = ""

    fun open(raw: String) {
        val u = fixUrl(raw)
        home = false
        val v = view
        if (v == null) { pending = u; return }
        if (needsDesktop(u) && !desktop) setDesktop(true, reload = false)
        v.loadUrl(u)
    }

    fun setDesktop(on: Boolean, reload: Boolean = true) {
        desktop = on
        val v = view ?: return
        val chrome = Regex("Chrome/([\\d.]+)").find(mobileUa)?.groupValues?.get(1) ?: "124.0.0.0"
        v.settings.userAgentString = if (on)
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/$chrome Safari/537.36"
        else mobileUa
        v.settings.loadWithOverviewMode = on
        if (reload) v.reload()
    }

    fun exitFull() {
        customCb?.onCustomViewHidden()
        customCb = null
        custom = null
    }

    @SuppressLint("SetJavaScriptEnabled")
    fun obtain(c: Context): WebView {
        view?.let { (it.parent as? ViewGroup)?.removeView(it); return it }
        val wv = WebView(c)
        view = wv
        mobileUa = WebSettings.getDefaultUserAgent(c)
            .replace("; wv", "")
            .replace(Regex("Version/[\\d.]+ "), "")
        wv.keepScreenOn = true
        wv.settings.apply {
            javaScriptEnabled = true
            domStorageEnabled = true
            databaseEnabled = true
            mediaPlaybackRequiresUserGesture = false
            useWideViewPort = true
            builtInZoomControls = true
            displayZoomControls = false
            allowFileAccess = false
            javaScriptCanOpenWindowsAutomatically = false
            setSupportMultipleWindows(false) // popup ads block; target=_blank isi tab mai khulega
            mixedContentMode = WebSettings.MIXED_CONTENT_COMPATIBILITY_MODE
            userAgentString = mobileUa
        }
        CookieManager.getInstance().setAcceptCookie(true)
        CookieManager.getInstance().setAcceptThirdPartyCookies(wv, true)

        wv.webViewClient = object : WebViewClient() {
            override fun shouldOverrideUrlLoading(view: WebView, request: WebResourceRequest): Boolean {
                val url = request.url.toString()
                val scheme = request.url.scheme?.lowercase()
                if (scheme == "http" || scheme == "https") {
                    val fixed = fixUrl(url)
                    if (fixed != url || (needsDesktop(url) && !desktop)) {
                        if (needsDesktop(fixed) && !desktop) setDesktop(true, reload = false)
                        view.loadUrl(fixed)
                        return true
                    }
                    return false
                }
                if (scheme == "intent") {
                    try {
                        val i = Intent.parseUri(url, Intent.URI_INTENT_SCHEME)
                        val fb = i.getStringExtra("browser_fallback_url")
                        if (fb != null) { view.loadUrl(fixUrl(fb)); return true }
                    } catch (_: Exception) {}
                    return true
                }
                // mailto / tel / whatsapp bahar kholo; baqi app-links (zoomus:// waghera) ignore, taake class browser mai hi rahe
                if (scheme in setOf("mailto", "tel", "sms", "whatsapp")) {
                    try { c.startActivity(Intent(Intent.ACTION_VIEW, request.url).addFlags(Intent.FLAG_ACTIVITY_NEW_TASK)) } catch (_: Exception) {}
                }
                return true
            }

            override fun shouldInterceptRequest(view: WebView, request: WebResourceRequest): WebResourceResponse? {
                val u = request.url
                if (adblock && isAd(u)) {
                    main.post { blocked++ }
                    return WebResourceResponse("text/plain", "utf-8", ByteArrayInputStream(ByteArray(0)))
                }
                val host = u.host ?: ""
                if (!host.endsWith("googlevideo.com") && !host.contains("youtube")) {
                    val ext = (u.lastPathSegment ?: "").substringAfterLast('.', "").lowercase()
                    if (ext in MEDIA_EXT) {
                        val s = u.toString()
                        main.post { if (s !in media && media.size < 50) media.add(s) }
                    }
                }
                return null
            }

            override fun onPageStarted(view: WebView, url: String, favicon: Bitmap?) {
                this@WebState.url = url
                media.clear()
            }

            override fun onPageFinished(view: WebView, url: String) {
                this@WebState.url = url
                inject(view, url)
            }

            override fun doUpdateVisitedHistory(view: WebView, url: String, isReload: Boolean) {
                this@WebState.url = url
                inject(view, url)
            }
        }

        wv.webChromeClient = object : WebChromeClient() {
            override fun onProgressChanged(view: WebView, newProgress: Int) { progress = newProgress }
            override fun onReceivedTitle(view: WebView, t: String?) { title = t ?: "" }

            override fun onPermissionRequest(request: PermissionRequest) {
                val cb = onPerm
                if (cb != null) cb(request) else grantAvailable(c, request)
            }

            override fun onShowCustomView(v: View, callback: CustomViewCallback) {
                custom = v
                customCb = callback
            }

            override fun onHideCustomView() {
                custom = null
                customCb = null
            }

            override fun onShowFileChooser(
                webView: WebView, filePathCallback: ValueCallback<Array<Uri>>, fileChooserParams: FileChooserParams
            ): Boolean = onFile?.invoke(filePathCallback, fileChooserParams) ?: false
        }

        wv.setDownloadListener { url, ua, cd, mime, _ -> webDownload(c, url, ua, cd, mime) }

        wv.setOnLongClickListener {
            val h = wv.hitTestResult
            when (h.type) {
                WebView.HitTestResult.SRC_ANCHOR_TYPE,
                WebView.HitTestResult.IMAGE_TYPE,
                WebView.HitTestResult.SRC_IMAGE_ANCHOR_TYPE -> {
                    val x = h.extra
                    if (x != null) { onLong?.invoke(x); true } else false
                }
                else -> false
            }
        }

        if (desktop) setDesktop(true, reload = false)
        pending?.let { pending = null; open(it) }
        return wv
    }

    private fun inject(view: WebView, url: String) {
        if (adblock && (Uri.parse(url).host ?: "").contains("youtube.com")) {
            view.evaluateJavascript(YT_ADBLOCK_JS, null)
        }
    }
}

fun grantAvailable(ctx: Context, req: PermissionRequest) {
    fun has(p: String) = ContextCompat.checkSelfPermission(ctx, p) == PackageManager.PERMISSION_GRANTED
    val ok = req.resources.filter {
        when (it) {
            PermissionRequest.RESOURCE_VIDEO_CAPTURE -> has(Manifest.permission.CAMERA)
            PermissionRequest.RESOURCE_AUDIO_CAPTURE -> has(Manifest.permission.RECORD_AUDIO)
            PermissionRequest.RESOURCE_PROTECTED_MEDIA_ID -> true
            else -> false
        }
    }
    if (ok.isEmpty()) req.deny() else req.grant(ok.toTypedArray())
}

private data class Quick(val name: String, val url: String, val icon: ImageVector)

private val QUICK = listOf(
    Quick("Google Meet", "https://meet.google.com", Icons.Default.VideoCall),
    Quick("Zoom", "https://zoom.us/join", Icons.Default.Videocam),
    Quick("MS Teams", "https://teams.microsoft.com", Icons.Default.Groups),
    Quick("Classroom", "https://classroom.google.com", Icons.Default.School),
    Quick("Claude", "https://claude.ai", Icons.Default.AutoAwesome),
    Quick("YouTube", "https://m.youtube.com", Icons.Default.PlayCircle),
    Quick("Google", "https://www.google.com", Icons.Default.Search),
    Quick("Gmail", "https://mail.google.com", Icons.Default.Email),
)

@Composable
fun WebTab(s: WebState) {
    val ctx = LocalContext.current
    val focus = LocalFocusManager.current
    var input by remember { mutableStateOf("") }
    var editing by remember { mutableStateOf(false) }
    var showMedia by remember { mutableStateOf(false) }
    var longUrl by remember { mutableStateOf<String?>(null) }
    var menu by remember { mutableStateOf(false) }
    var pendingPerm by remember { mutableStateOf<PermissionRequest?>(null) }
    var fileCb by remember { mutableStateOf<ValueCallback<Array<Uri>>?>(null) }

    val permLauncher = rememberLauncherForActivityResult(ActivityResultContracts.RequestMultiplePermissions()) {
        pendingPerm?.let { grantAvailable(ctx, it) }
        pendingPerm = null
    }
    val fileLauncher = rememberLauncherForActivityResult(ActivityResultContracts.StartActivityForResult()) { r ->
        fileCb?.onReceiveValue(WebChromeClient.FileChooserParams.parseResult(r.resultCode, r.data))
        fileCb = null
    }

    DisposableEffect(s) {
        s.onPerm = { req ->
            fun has(p: String) = ContextCompat.checkSelfPermission(ctx, p) == PackageManager.PERMISSION_GRANTED
            val need = mutableListOf<String>()
            if (PermissionRequest.RESOURCE_VIDEO_CAPTURE in req.resources && !has(Manifest.permission.CAMERA)) need += Manifest.permission.CAMERA
            if (PermissionRequest.RESOURCE_AUDIO_CAPTURE in req.resources && !has(Manifest.permission.RECORD_AUDIO)) need += Manifest.permission.RECORD_AUDIO
            if (need.isEmpty()) grantAvailable(ctx, req)
            else { pendingPerm = req; permLauncher.launch(need.toTypedArray()) }
        }
        s.onFile = { cb, params ->
            fileCb?.onReceiveValue(null)
            fileCb = cb
            try { fileLauncher.launch(params.createIntent()); true } catch (e: Exception) { fileCb = null; false }
        }
        s.onLong = { longUrl = it }
        onDispose { s.onPerm = null; s.onFile = null; s.onLong = null }
    }

    LaunchedEffect(s.url) { if (!editing) input = s.url }

    fun go(text: String, yt: Boolean = false) {
        if (text.isBlank()) return
        focus.clearFocus()
        s.open(toUrl(text, yt))
    }

    BackHandler(!s.home && s.custom == null) {
        val v = s.view
        if (v != null && v.canGoBack()) v.goBack() else s.home = true
    }

    Column(Modifier.fillMaxSize()) {
        Row(
            Modifier.fillMaxWidth().background(Navy).padding(horizontal = 2.dp, vertical = 4.dp),
            verticalAlignment = Alignment.CenterVertically
        ) {
            IconButton(onClick = { s.home = true; focus.clearFocus() }) { Icon(Icons.Default.Home, "Home", tint = Color.White) }
            TextField(
                value = input,
                onValueChange = { input = it },
                singleLine = true,
                placeholder = { Text("Search ya link likho", fontSize = 14.sp) },
                keyboardOptions = KeyboardOptions(imeAction = ImeAction.Go),
                keyboardActions = KeyboardActions(onGo = { go(input) }),
                textStyle = TextStyle(fontSize = 14.sp),
                shape = RoundedCornerShape(24.dp),
                colors = TextFieldDefaults.colors(
                    focusedIndicatorColor = Color.Transparent,
                    unfocusedIndicatorColor = Color.Transparent
                ),
                modifier = Modifier.weight(1f).heightIn(min = 48.dp).onFocusChanged {
                    editing = it.isFocused
                    if (!it.isFocused && input.isBlank()) input = s.url
                }
            )
            BadgedBox(badge = { if (s.media.isNotEmpty()) Badge { Text("${s.media.size}") } }) {
                IconButton(onClick = { showMedia = true }) { Icon(Icons.Default.Download, "Downloads", tint = Color.White) }
            }
            Box {
                IconButton(onClick = { menu = true }) { Icon(Icons.Default.MoreVert, "Menu", tint = Color.White) }
                DropdownMenu(expanded = menu, onDismissRequest = { menu = false }) {
                    DropdownMenuItem(text = { Text("Reload") }, leadingIcon = { Icon(Icons.Default.Refresh, null) },
                        onClick = { menu = false; s.view?.reload() })
                    DropdownMenuItem(text = { Text("Aage (forward)") }, leadingIcon = { Icon(Icons.Default.ArrowForward, null) },
                        onClick = { menu = false; s.view?.let { if (it.canGoForward()) it.goForward() } })
                    DropdownMenuItem(text = { Text("YouTube pe search") }, leadingIcon = { Icon(Icons.Default.PlayCircle, null) },
                        onClick = { menu = false; go(input, yt = true) })
                    DropdownMenuItem(
                        text = { Text("Desktop mode") },
                        leadingIcon = { Icon(Icons.Default.Computer, null) },
                        trailingIcon = { Checkbox(checked = s.desktop, onCheckedChange = null) },
                        onClick = { menu = false; s.setDesktop(!s.desktop) })
                    DropdownMenuItem(
                        text = { Text("Ad block (${s.blocked} roke)") },
                        leadingIcon = { Icon(Icons.Default.Block, null) },
                        trailingIcon = { Checkbox(checked = s.adblock, onCheckedChange = null) },
                        onClick = { menu = false; s.adblock = !s.adblock; s.view?.reload() })
                    DropdownMenuItem(text = { Text("Is page ka link download karo") }, leadingIcon = { Icon(Icons.Default.FileDownload, null) },
                        onClick = { menu = false; if (s.url.isNotBlank()) webDownload(ctx, s.url, s.view?.settings?.userAgentString, null, null) })
                    DropdownMenuItem(text = { Text("History/cookies saaf (logout)") }, leadingIcon = { Icon(Icons.Default.DeleteSweep, null) },
                        onClick = {
                            menu = false
                            CookieManager.getInstance().removeAllCookies(null)
                            WebStorage.getInstance().deleteAllData()
                            s.view?.clearCache(true); s.view?.clearHistory()
                            Toast.makeText(ctx, "Sab saaf ho gaya", Toast.LENGTH_SHORT).show()
                        })
                }
            }
        }
        if (!s.home && s.progress in 1..99) {
            LinearProgressIndicator(progress = { s.progress / 100f }, modifier = Modifier.fillMaxWidth())
        }
        Box(Modifier.weight(1f).fillMaxWidth()) {
            AndroidView(factory = { c -> s.obtain(c) }, modifier = Modifier.fillMaxSize())
            if (s.home) WebHome(onOpen = { s.open(it) }, onSearch = { yt -> go(input, yt) }, hasText = input.isNotBlank() && input != s.url) {
                val cm = ctx.getSystemService(Context.CLIPBOARD_SERVICE) as ClipboardManager
                val t = cm.primaryClip?.takeIf { it.itemCount > 0 }?.getItemAt(0)?.coerceToText(ctx)?.toString()?.trim()
                if (t.isNullOrBlank()) Toast.makeText(ctx, "Clipboard khali hai", Toast.LENGTH_SHORT).show()
                else s.open(toUrl(t))
            }
        }
    }

    if (showMedia) {
        AlertDialog(
            onDismissRequest = { showMedia = false },
            title = { Text("Is page ki videos/audio") },
            text = {
                if (s.media.isEmpty()) {
                    Text("Abhi koi video file nahi mili. Video play karo, phir yahan dekho. Kisi link/tasveer ko dabaye rakho (long-press) to bhi download ho sakta hai.\n\nNote: YouTube apni videos ko protect karta hai, wo yahan download nahi hoti.")
                } else {
                    LazyColumn(Modifier.heightIn(max = 400.dp)) {
                        items(s.media.toList()) { m ->
                            Row(Modifier.fillMaxWidth().padding(vertical = 4.dp), verticalAlignment = Alignment.CenterVertically) {
                                Text(
                                    Uri.parse(m).lastPathSegment ?: m,
                                    Modifier.weight(1f), maxLines = 2, overflow = TextOverflow.Ellipsis, fontSize = 13.sp
                                )
                                IconButton(onClick = { webDownload(ctx, m, s.view?.settings?.userAgentString, null, null) }) {
                                    Icon(Icons.Default.Download, "Download")
                                }
                            }
                        }
                    }
                }
            },
            confirmButton = { TextButton(onClick = { showMedia = false }) { Text("Theek hai") } }
        )
    }

    longUrl?.let { u ->
        AlertDialog(
            onDismissRequest = { longUrl = null },
            title = { Text("Link") },
            text = { Text(u, maxLines = 4, overflow = TextOverflow.Ellipsis, fontSize = 13.sp) },
            confirmButton = {
                TextButton(onClick = { longUrl = null; webDownload(ctx, u, s.view?.settings?.userAgentString, null, null) }) { Text("Download") }
            },
            dismissButton = {
                Row {
                    TextButton(onClick = {
                        longUrl = null
                        val cm = ctx.getSystemService(Context.CLIPBOARD_SERVICE) as ClipboardManager
                        cm.setPrimaryClip(android.content.ClipData.newPlainText("link", u))
                    }) { Text("Copy") }
                    TextButton(onClick = { longUrl = null; s.open(u) }) { Text("Kholo") }
                }
            }
        )
    }
}

@Composable
private fun WebHome(onOpen: (String) -> Unit, onSearch: (Boolean) -> Unit, hasText: Boolean, onPaste: () -> Unit) {
    Column(
        Modifier.fillMaxSize().background(MaterialTheme.colorScheme.background).verticalScroll(rememberScrollState()).padding(16.dp),
        verticalArrangement = Arrangement.spacedBy(12.dp)
    ) {
        Text("FU Browser", fontSize = 22.sp, color = Navy)
        Text("Class link yahan kholo — app install kiye baghair browser mai hi join ho jaye gi. Ads block, downloads Download/FU mai.", fontSize = 13.sp, color = Color.Gray)
        Button(onClick = onPaste, modifier = Modifier.fillMaxWidth()) {
            Icon(Icons.Default.ContentPaste, null); Spacer(Modifier.width(8.dp)); Text("Copy kiya hua class link kholo")
        }
        if (hasText) {
            Row(horizontalArrangement = Arrangement.spacedBy(8.dp)) {
                OutlinedButton(onClick = { onSearch(false) }, modifier = Modifier.weight(1f)) { Text("Google search") }
                OutlinedButton(onClick = { onSearch(true) }, modifier = Modifier.weight(1f)) { Text("YouTube search") }
            }
        }
        QUICK.chunked(2).forEach { row ->
            Row(horizontalArrangement = Arrangement.spacedBy(12.dp)) {
                row.forEach { q ->
                    Card(
                        Modifier.weight(1f).clickable { onOpen(q.url) },
                        colors = CardDefaults.cardColors(containerColor = MaterialTheme.colorScheme.primaryContainer)
                    ) {
                        Row(Modifier.padding(14.dp), verticalAlignment = Alignment.CenterVertically) {
                            Icon(q.icon, null, tint = Teal)
                            Spacer(Modifier.width(10.dp))
                            Text(q.name, fontSize = 15.sp)
                        }
                    }
                }
                if (row.size == 1) Spacer(Modifier.weight(1f))
            }
        }
        Text(
            "Tips: Meet/Zoom/Teams khud desktop mode mai khulte hain (mic/camera allow kar dena). Screen class ke dauran band nahi hogi. Login ek baar karo, yaad rahega.",
            fontSize = 12.sp, color = Color.Gray
        )
    }
}

/** Full-screen video (YouTube / class screen share) — App ke sab se upar dikhata hai. */
@Composable
fun WebFullscreen(s: WebState) {
    val v = s.custom ?: return
    val act = LocalContext.current as? Activity
    DisposableEffect(v) {
        act?.requestedOrientation = ActivityInfo.SCREEN_ORIENTATION_SENSOR_LANDSCAPE
        onDispose { act?.requestedOrientation = ActivityInfo.SCREEN_ORIENTATION_UNSPECIFIED }
    }
    BackHandler { s.exitFull() }
    key(v) {
        AndroidView(
            factory = { c ->
                FrameLayout(c).apply {
                    setBackgroundColor(android.graphics.Color.BLACK)
                    (v.parent as? ViewGroup)?.removeView(v)
                    addView(v, FrameLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.MATCH_PARENT))
                }
            },
            modifier = Modifier.fillMaxSize()
        )
    }
}
