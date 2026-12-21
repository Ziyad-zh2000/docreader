package com.myapps.docreader

import android.annotation.SuppressLint
import android.content.ClipboardManager
import android.content.Context
import android.content.Intent
import android.graphics.Bitmap
import android.graphics.BitmapFactory
import android.graphics.Matrix
import android.net.Uri
import android.os.Build
import android.os.Bundle
import android.os.CancellationSignal
import android.os.ParcelFileDescriptor
import android.print.PageRange
import android.print.PrintAttributes
import android.print.PrintDocumentAdapter
import android.print.PrintDocumentInfo
import android.print.PrintManager
import android.text.InputType
import android.util.Base64
import android.view.Menu
import android.view.MenuItem
import android.view.View
import android.view.inputmethod.EditorInfo
import android.view.inputmethod.InputMethodManager
import android.webkit.JavascriptInterface
import android.webkit.WebChromeClient
import android.webkit.WebResourceRequest
import android.webkit.WebResourceResponse
import android.webkit.WebView
import android.webkit.WebViewClient
import android.widget.EditText
import android.widget.Toast
import androidx.activity.OnBackPressedCallback
import androidx.activity.result.contract.ActivityResultContracts
import androidx.appcompat.app.AppCompatActivity
import androidx.core.content.FileProvider
import androidx.exifinterface.media.ExifInterface
import androidx.lifecycle.lifecycleScope
import androidx.webkit.WebViewAssetLoader
import com.google.android.material.dialog.MaterialAlertDialogBuilder
import com.myapps.docreader.databinding.ActivityViewerBinding
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.launch
import kotlinx.coroutines.withContext
import org.json.JSONObject
import java.io.ByteArrayInputStream
import java.io.ByteArrayOutputStream
import java.io.File
import java.io.FileOutputStream
import java.io.InputStream

class ViewerActivity : AppCompatActivity() {

    private lateinit var b: ActivityViewerBinding
    private var uri: Uri? = null
    private var name = "Document"
    private var mime: String? = null
    private var newDoc = false

    private var kind = ""
    private var editable = false
    private var jsSearch = false
    private var pages = 0
    private var editing = false
    private var dirty = false
    private var pendingSave: ByteArray? = null

    private val assetHost = "appassets.androidplatform.net"

    private val createDoc = registerForActivityResult(ActivityResultContracts.StartActivityForResult()) { res ->
        val bytes = pendingSave
        pendingSave = null
        val out = res.data?.data
        if (res.resultCode != RESULT_OK || out == null || bytes == null) {
            js("Editor.onSaved(false)")
            return@registerForActivityResult
        }
        lifecycleScope.launch {
            val ok = withContext(Dispatchers.IO) { write(out, bytes) }
            if (ok) {
                try {
                    contentResolver.takePersistableUriPermission(out, Intent.FLAG_GRANT_READ_URI_PERMISSION or Intent.FLAG_GRANT_WRITE_URI_PERMISSION)
                } catch (_: Exception) {}
                uri = out
                name = Docs.displayName(this@ViewerActivity, out)
                newDoc = false
                supportActionBar?.title = name
                Docs.addRecent(this@ViewerActivity, Doc(out.toString(), name, bytes.size.toLong()))
            }
            js("Editor.onSaved($ok, ${JSONObject.quote(name)})")
        }
    }

    private val pickImage = registerForActivityResult(ActivityResultContracts.GetContent()) { img ->
        if (img == null) return@registerForActivityResult
        lifecycleScope.launch {
            val data = withContext(Dispatchers.IO) { loadImage(img) }
            if (data == null) toast("Image illisible")
            else js("Editor.insertImage('data:image/jpeg;base64,${data.first}', ${data.second}, ${data.third})")
        }
    }

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        b = ActivityViewerBinding.inflate(layoutInflater)
        setContentView(b.root)
        setSupportActionBar(b.toolbar)
        supportActionBar?.setDisplayHomeAsUpEnabled(true)

        readIntent(intent)
        supportActionBar?.title = name
        setupWeb()
        setupFind()
        b.fabEdit.setOnClickListener { js("App.startEdit()") }
        // files opened from WhatsApp and others come straight here: check for updates here too
        Updater.check(this, lifecycleScope)

        onBackPressedDispatcher.addCallback(this, object : OnBackPressedCallback(true) {
            override fun handleOnBackPressed() {
                when {
                    b.findBar.visibility == View.VISIBLE -> closeFind()
                    editing -> js("Editor.close()")
                    else -> finish()
                }
            }
        })
    }

    private fun readIntent(i: Intent) {
        newDoc = i.getBooleanExtra("newDoc", false)
        if (newDoc) {
            name = "Document.docx"
            return
        }
        uri = when (i.action) {
            Intent.ACTION_SEND -> if (Build.VERSION.SDK_INT >= 33) i.getParcelableExtra(Intent.EXTRA_STREAM, Uri::class.java)
                else @Suppress("DEPRECATION") i.getParcelableExtra(Intent.EXTRA_STREAM)
            else -> i.data
        }
        mime = i.type ?: uri?.let { contentResolver.getType(it) }
        val u = uri ?: return
        name = i.getStringExtra("name") ?: Docs.displayName(this, u)
        if (!name.contains('.')) {
            val ext = Docs.extForMime(mime)
            if (ext.isNotEmpty()) name = "$name.$ext"
        }
        if (u.scheme == "content") {
            try {
                contentResolver.takePersistableUriPermission(u, Intent.FLAG_GRANT_READ_URI_PERMISSION)
            } catch (_: Exception) {}
        }
        Docs.addRecent(this, Doc(u.toString(), name, Docs.size(this, u), folder = i.getStringExtra("folder") ?: ""))
    }

    private fun openStream(u: Uri): InputStream? = try {
        if (u.scheme == "file") File(u.path!!).inputStream() else contentResolver.openInputStream(u)
    } catch (e: Exception) { null }

    // Word 97-2003 (.doc) with its layout, converted on this background thread (Apache POI)
    private fun docAsHtml(u: Uri): WebResourceResponse {
        val fail = { msg: String ->
            WebResourceResponse("text/plain", "utf-8", 500, "Conversion failed", null, ByteArrayInputStream(msg.toByteArray()))
        }
        return try {
            val html = openStream(u)?.use { DocHtml.convert(java.io.BufferedInputStream(it)) } ?: return fail("open")
            WebResourceResponse("text/html", "utf-8", ByteArrayInputStream(html.toByteArray(Charsets.UTF_8)))
        } catch (e: Throwable) {
            fail(e.toString())
        }
    }

    @SuppressLint("SetJavaScriptEnabled")
    private fun setupWeb() {
        val loader = WebViewAssetLoader.Builder()
            .setDomain(assetHost)
            .addPathHandler("/assets/", WebViewAssetLoader.AssetsPathHandler(this))
            .addPathHandler("/doc/", WebViewAssetLoader.PathHandler { path ->
                val u = uri ?: return@PathHandler WebResourceResponse("text/plain", null, 404, "Not found", null, ByteArrayInputStream(ByteArray(0)))
                if (path == "html") return@PathHandler docAsHtml(u)
                val s = openStream(u)
                if (s == null) WebResourceResponse("text/plain", null, 404, "Not found", null, ByteArrayInputStream(ByteArray(0)))
                else WebResourceResponse("application/octet-stream", null, s)
            })
            .build()

        val w = b.web
        w.settings.apply {
            javaScriptEnabled = true
            domStorageEnabled = true
            allowFileAccess = false
            allowContentAccess = false
            builtInZoomControls = true
            displayZoomControls = false
            setSupportZoom(true)
            useWideViewPort = true
            loadWithOverviewMode = false
            textZoom = 100
            mediaPlaybackRequiresUserGesture = true
        }
        w.addJavascriptInterface(Bridge(), "Android")
        w.webChromeClient = WebChromeClient()
        w.webViewClient = object : WebViewClient() {
            override fun shouldInterceptRequest(view: WebView, req: WebResourceRequest): WebResourceResponse? {
                val r = loader.shouldInterceptRequest(req.url)
                if (r != null) return r
                // documents stay offline: no remote images, trackers or fonts
                if (req.url.scheme == "http" || req.url.scheme == "https") {
                    if (req.url.host != assetHost) return WebResourceResponse("text/plain", null, 204, "Blocked", null, ByteArrayInputStream(ByteArray(0)))
                }
                return null
            }

            override fun shouldOverrideUrlLoading(view: WebView, req: WebResourceRequest): Boolean {
                val url = req.url
                if (url.host == assetHost) return false
                if (url.scheme in listOf("http", "https", "mailto", "tel")) {
                    try { startActivity(Intent(Intent.ACTION_VIEW, url)) } catch (_: Exception) {}
                }
                return true
            }
        }
        w.loadUrl("https://$assetHost/assets/web/index.html")
    }

    private fun js(code: String) {
        b.web.post { b.web.evaluateJavascript(code, null) }
    }

    /* ---------------- bridge called from the page ---------------- */

    inner class Bridge {
        @JavascriptInterface
        fun meta(): String = JSONObject()
            .put("name", name)
            .put("mime", mime ?: "")
            .put("newDoc", newDoc)
            .put("src", "/doc/file")
            .toString()

        @JavascriptInterface
        fun onLoaded(json: String) = runOnUiThread {
            val o = try { JSONObject(json) } catch (e: Exception) { JSONObject() }
            kind = o.optString("kind")
            editable = o.optBoolean("editable")
            jsSearch = o.optString("search") == "js"
            pages = o.optInt("pages")
            if (o.optBoolean("editing")) setEditing(true)
            updateFab()
            if (pages > 0) supportActionBar?.subtitle = if (kind == "pdf") "Page 1 / $pages" else "$pages ${if (kind == "pptx" || kind == "ppt" || kind == "odp") "diapositives" else "pages"}"
            invalidateOptionsMenu()
        }

        @JavascriptInterface
        fun onError(msg: String) = runOnUiThread { toast(msg) }

        @JavascriptInterface
        fun onPage(cur: Int, total: Int) = runOnUiThread {
            if (!editing) supportActionBar?.subtitle = "Page $cur / $total"
        }

        @JavascriptInterface
        fun onSearch(result: String) = runOnUiThread {
            b.findCount.text = if (result.isEmpty()) "Introuvable" else result
        }

        @JavascriptInterface
        fun setEditing(on: Boolean) = runOnUiThread { this@ViewerActivity.setEditing(on) }

        @JavascriptInterface
        fun setDirty(d: Boolean) { dirty = d }

        @JavascriptInterface
        fun saveDocx(b64: String, mode: String) {
            val bytes = try { Base64.decode(b64, Base64.DEFAULT) } catch (e: Exception) { null }
            runOnUiThread {
                if (bytes == null) { js("Editor.onSaved(false)"); return@runOnUiThread }
                when (mode) {
                    "share" -> shareBytes(bytes)
                    "saveas" -> saveAs(bytes)
                    else -> saveInPlace(bytes)
                }
            }
        }

        @JavascriptInterface
        fun pickImage() = runOnUiThread { pickImage.launch("image/*") }

        @JavascriptInterface
        fun clipboardText(): String? {
            val cm = getSystemService(Context.CLIPBOARD_SERVICE) as ClipboardManager
            val clip = cm.primaryClip ?: return null
            if (clip.itemCount == 0) return null
            return clip.getItemAt(0).coerceToText(this@ViewerActivity)?.toString()
        }

        @JavascriptInterface
        fun printPage(title: String) = runOnUiThread { print(title) }

        @JavascriptInterface
        fun close() = runOnUiThread { finish() }
    }

    private fun canEdit() = editable || kind in listOf("doc", "text", "rtf", "odt", "markdown")

    /** big "Modifier" button on every Word file (and "Modifier en Word" on PDFs / text) */
    private fun updateFab() {
        b.fabEdit.visibility = if (canEdit() && !editing) View.VISIBLE else View.GONE
        b.fabEdit.text = when (kind) {
            "docx" -> "Modifier"
            "pdf" -> "Modifier en Word"
            else -> "Modifier dans Word"
        }
    }

    private fun setEditing(on: Boolean) {
        editing = on
        updateFab()
        b.toolbar.visibility = if (on) View.GONE else View.VISIBLE
        b.web.settings.setSupportZoom(!on)
        b.web.settings.builtInZoomControls = !on
        if (on) {
            while (b.web.zoomOut()) { /* back to 100% */ }
            closeFind()
        } else invalidateOptionsMenu()
    }

    /* ---------------- saving ---------------- */

    private fun saveInPlace(bytes: ByteArray) {
        val u = uri
        if (u == null || newDoc || !name.endsWith(".docx", true)) { saveAs(bytes); return }
        lifecycleScope.launch {
            val ok = withContext(Dispatchers.IO) { write(u, bytes) }
            if (ok) {
                js("Editor.onSaved(true, ${JSONObject.quote(name)})")
                Docs.addRecent(this@ViewerActivity, Doc(u.toString(), name, bytes.size.toLong()))
            } else {
                toast("Ce fichier est en lecture seule. Choisissez où enregistrer la copie.")
                saveAs(bytes)
            }
        }
    }

    private fun saveAs(bytes: ByteArray) {
        pendingSave = bytes
        val base = name.substringBeforeLast('.')
        val i = Intent(Intent.ACTION_CREATE_DOCUMENT).apply {
            addCategory(Intent.CATEGORY_OPENABLE)
            type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            putExtra(Intent.EXTRA_TITLE, "$base.docx")
        }
        try { createDoc.launch(i) } catch (e: Exception) { pendingSave = null; js("Editor.onSaved(false)") }
    }

    private fun write(u: Uri, bytes: ByteArray): Boolean = try {
        if (u.scheme == "file") {
            FileOutputStream(File(u.path!!)).use { it.write(bytes) }
        } else {
            val os = try { contentResolver.openOutputStream(u, "wt") } catch (e: Exception) { null }
                ?: contentResolver.openOutputStream(u, "w")
            os!!.use { it.write(bytes) }
        }
        true
    } catch (e: Exception) { false }

    /* ---------------- sharing / opening elsewhere ---------------- */

    private fun shareableUri(): Uri? {
        val u = uri ?: return null
        if (u.scheme == "file") return FileProvider.getUriForFile(this, "$packageName.files", File(u.path!!))
        return u
    }

    private fun shareBytes(bytes: ByteArray) {
        val dir = File(cacheDir, "share").apply { mkdirs() }
        val f = File(dir, name.substringBeforeLast('.') + ".docx")
        f.writeBytes(bytes)
        val su = FileProvider.getUriForFile(this, "$packageName.files", f)
        share(su, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    }

    private fun share(su: Uri, type: String?) {
        val i = Intent(Intent.ACTION_SEND).apply {
            this.type = type ?: "application/octet-stream"
            putExtra(Intent.EXTRA_STREAM, su)
            addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
        }
        startActivity(Intent.createChooser(i, "Partager"))
    }

    private fun openWith() {
        val su = shareableUri() ?: return
        val i = Intent(Intent.ACTION_VIEW).apply {
            setDataAndType(su, mime ?: contentResolver.getType(su) ?: "*/*")
            addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
        }
        try { startActivity(Intent.createChooser(i, "Ouvrir avec")) } catch (e: Exception) { toast("Aucune autre application") }
    }

    /* ---------------- printing ---------------- */

    private fun print(title: String) {
        val pm = getSystemService(Context.PRINT_SERVICE) as PrintManager
        val u = uri
        if (kind == "pdf" && !editing && u != null) {
            pm.print(title, PdfFileAdapter(u, name), null)
        } else {
            pm.print(title, b.web.createPrintDocumentAdapter(title), PrintAttributes.Builder().setMediaSize(PrintAttributes.MediaSize.ISO_A4).build())
        }
    }

    private inner class PdfFileAdapter(val u: Uri, val title: String) : PrintDocumentAdapter() {
        override fun onLayout(old: PrintAttributes?, new: PrintAttributes?, cancel: CancellationSignal?, cb: LayoutResultCallback, extras: Bundle?) {
            if (cancel?.isCanceled == true) { cb.onLayoutCancelled(); return }
            cb.onLayoutFinished(PrintDocumentInfo.Builder(title).setContentType(PrintDocumentInfo.CONTENT_TYPE_DOCUMENT).build(), true)
        }

        override fun onWrite(pages: Array<out PageRange>?, dest: ParcelFileDescriptor, cancel: CancellationSignal?, cb: WriteResultCallback) {
            try {
                openStream(u)!!.use { input -> FileOutputStream(dest.fileDescriptor).use { input.copyTo(it) } }
                cb.onWriteFinished(arrayOf(PageRange.ALL_PAGES))
            } catch (e: Exception) { cb.onWriteFailed(e.message) }
        }
    }

    /* ---------------- images for the editor ---------------- */

    private fun loadImage(u: Uri): Triple<String, Int, Int>? = try {
        val opts = BitmapFactory.Options().apply { inJustDecodeBounds = true }
        contentResolver.openInputStream(u)!!.use { BitmapFactory.decodeStream(it, null, opts) }
        var sample = 1
        while (opts.outWidth / sample > 2000 || opts.outHeight / sample > 2000) sample *= 2
        var bmp = contentResolver.openInputStream(u)!!.use {
            BitmapFactory.decodeStream(it, null, BitmapFactory.Options().apply { inSampleSize = sample })
        }!!
        val rot = try {
            contentResolver.openInputStream(u)!!.use {
                when (ExifInterface(it).getAttributeInt(ExifInterface.TAG_ORIENTATION, ExifInterface.ORIENTATION_NORMAL)) {
                    ExifInterface.ORIENTATION_ROTATE_90 -> 90f
                    ExifInterface.ORIENTATION_ROTATE_180 -> 180f
                    ExifInterface.ORIENTATION_ROTATE_270 -> 270f
                    else -> 0f
                }
            }
        } catch (e: Exception) { 0f }
        if (rot != 0f) bmp = Bitmap.createBitmap(bmp, 0, 0, bmp.width, bmp.height, Matrix().apply { postRotate(rot) }, true)
        val max = 1600
        if (bmp.width > max || bmp.height > max) {
            val s = max.toFloat() / maxOf(bmp.width, bmp.height)
            bmp = Bitmap.createScaledBitmap(bmp, (bmp.width * s).toInt(), (bmp.height * s).toInt(), true)
        }
        val bos = ByteArrayOutputStream()
        bmp.compress(Bitmap.CompressFormat.JPEG, 85, bos)
        Triple(Base64.encodeToString(bos.toByteArray(), Base64.NO_WRAP), bmp.width, bmp.height)
    } catch (e: Exception) { null }

    /* ---------------- find in document ---------------- */

    private fun setupFind() {
        b.web.setFindListener { active, count, done ->
            if (done && !jsSearch) b.findCount.text = if (count == 0) "0" else "${active + 1}/$count"
        }
        b.findText.setOnEditorActionListener { _, id, _ ->
            if (id == EditorInfo.IME_ACTION_SEARCH) { runFind(true, fresh = true); true } else false
        }
        b.findNext.setOnClickListener { runFind(true) }
        b.findPrev.setOnClickListener { runFind(false) }
        b.findClose.setOnClickListener { closeFind() }
    }

    private var lastQuery = ""
    private fun runFind(forward: Boolean, fresh: Boolean = false) {
        val q = b.findText.text.toString()
        if (q.isBlank()) return
        hideKeyboard()
        if (jsSearch) {
            js("App.search(${JSONObject.quote(q)}, $forward).then(r => Android.onSearch(r))")
        } else {
            if (fresh || q != lastQuery) b.web.findAllAsync(q) else b.web.findNext(forward)
        }
        lastQuery = q
    }

    private fun openFind() {
        b.findBar.visibility = View.VISIBLE
        b.findText.requestFocus()
        (getSystemService(Context.INPUT_METHOD_SERVICE) as InputMethodManager).showSoftInput(b.findText, 0)
    }

    private fun closeFind() {
        if (b.findBar.visibility != View.VISIBLE) return
        b.findBar.visibility = View.GONE
        b.web.clearMatches()
        if (jsSearch) js("App.clearSearch && App.clearSearch()")
        b.findCount.text = ""
        lastQuery = ""
        hideKeyboard()
    }

    private fun hideKeyboard() {
        (getSystemService(Context.INPUT_METHOD_SERVICE) as InputMethodManager).hideSoftInputFromWindow(b.findText.windowToken, 0)
    }

    /* ---------------- menu ---------------- */

    override fun onCreateOptionsMenu(menu: Menu): Boolean {
        menuInflater.inflate(R.menu.viewer, menu)
        return true
    }

    override fun onPrepareOptionsMenu(menu: Menu): Boolean {
        menu.findItem(R.id.m_edit).apply {
            isVisible = canEdit()
            title = when (kind) { "docx" -> "Modifier"; "pdf" -> "Modifier en Word"; else -> "Modifier dans Word" }
        }
        menu.findItem(R.id.m_page).isVisible = kind == "pdf" && pages > 1
        val hasFile = uri != null
        menu.findItem(R.id.m_share).isVisible = hasFile
        menu.findItem(R.id.m_openwith).isVisible = hasFile
        return true
    }

    override fun onOptionsItemSelected(item: MenuItem): Boolean {
        when (item.itemId) {
            android.R.id.home -> onBackPressedDispatcher.onBackPressed()
            R.id.m_edit -> js("App.startEdit()")
            R.id.m_find -> openFind()
            R.id.m_page -> askPage()
            R.id.m_share -> shareableUri()?.let { share(it, mime ?: contentResolver.getType(it)) }
            R.id.m_openwith -> openWith()
            R.id.m_print -> print(name.substringBeforeLast('.'))
            R.id.m_info -> showInfo()
            else -> return super.onOptionsItemSelected(item)
        }
        return true
    }

    private fun askPage() {
        val input = EditText(this).apply {
            inputType = InputType.TYPE_CLASS_NUMBER
            hint = "1 – $pages"
            setPadding(48, 32, 48, 32)
        }
        MaterialAlertDialogBuilder(this)
            .setTitle("Aller à la page")
            .setView(input)
            .setPositiveButton("OK") { _, _ -> input.text.toString().toIntOrNull()?.let { js("App.gotoPage($it)") } }
            .setNegativeButton("Annuler", null)
            .show()
    }

    private fun showInfo() {
        val u = uri
        val size = if (u != null) Docs.human(Docs.size(this, u)) else "—"
        val type = DocType.of(name).label
        MaterialAlertDialogBuilder(this)
            .setTitle("Propriétés")
            .setMessage("Nom : $name\nType : $type\nTaille : $size${if (pages > 0) "\nPages : $pages" else ""}\n\nEmplacement :\n${u?.let { if (it.scheme == "file") it.path else it.toString() } ?: "—"}")
            .setPositiveButton("OK", null)
            .show()
    }

    private fun toast(msg: String) = Toast.makeText(this, msg, Toast.LENGTH_LONG).show()

    override fun onDestroy() {
        b.web.destroy()
        super.onDestroy()
    }
}
