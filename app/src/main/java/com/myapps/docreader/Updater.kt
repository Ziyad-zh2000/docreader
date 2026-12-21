package com.myapps.docreader

import android.app.Activity
import android.content.Context
import android.content.Intent
import android.net.Uri
import android.os.Build
import android.provider.Settings
import android.widget.Toast
import androidx.core.content.FileProvider
import androidx.lifecycle.LifecycleCoroutineScope
import com.google.android.material.dialog.MaterialAlertDialogBuilder
import com.google.android.material.progressindicator.LinearProgressIndicator
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.launch
import kotlinx.coroutines.withContext
import org.json.JSONObject
import java.io.File
import java.net.HttpURLConnection
import java.net.URL

/**
 * Checks the public releases repo for a newer APK and installs it.
 * The only network access of the app; documents never leave the phone.
 */
object Updater {
    /** public repo whose GitHub releases carry the APK (CI publishes one per build) */
    const val RELEASES_REPO = "Ziyad-zh2000/docreader"
    private const val PREFS = "update"
    private const val DAY = 3600L * 1000 // at most once an hour

    data class Release(val code: Int, val name: String, val apkUrl: String, val notes: String)

    private fun currentCode(ctx: Context): Int {
        val pi = ctx.packageManager.getPackageInfo(ctx.packageName, 0)
        return if (Build.VERSION.SDK_INT >= 28) pi.longVersionCode.toInt() else @Suppress("DEPRECATION") pi.versionCode
    }

    private fun fetchLatest(): Release? {
        val c = URL("https://api.github.com/repos/$RELEASES_REPO/releases/latest").openConnection() as HttpURLConnection
        c.setRequestProperty("Accept", "application/vnd.github+json")
        c.setRequestProperty("User-Agent", "DocReader-app")
        c.connectTimeout = 10000
        c.readTimeout = 15000
        try {
            if (c.responseCode != 200) return null
            val o = JSONObject(c.inputStream.bufferedReader().readText())
            val tag = o.optString("tag_name")
            val code = Regex("(\\d+)$").find(tag)?.groupValues?.get(1)?.toIntOrNull() ?: return null
            val assets = o.optJSONArray("assets") ?: return null
            var url: String? = null
            for (i in 0 until assets.length()) {
                val a = assets.getJSONObject(i)
                if (a.optString("name").endsWith(".apk")) { url = a.optString("browser_download_url"); break }
            }
            return Release(code, tag, url ?: return null, o.optString("body"))
        } finally { c.disconnect() }
    }

    /** quiet check at most once a day; manual = true always checks and reports */
    fun check(act: Activity, scope: LifecycleCoroutineScope, manual: Boolean = false) {
        val prefs = act.getSharedPreferences(PREFS, Context.MODE_PRIVATE)
        if (!manual && System.currentTimeMillis() - prefs.getLong("last", 0) < DAY) return
        scope.launch {
            val rel = withContext(Dispatchers.IO) { try { fetchLatest() } catch (e: Exception) { null } }
            prefs.edit().putLong("last", System.currentTimeMillis()).apply()
            if (act.isFinishing) return@launch
            if (rel == null) { if (manual) toast(act, "Impossible de vérifier les mises à jour (pas de connexion ?)"); return@launch }
            if (rel.code <= currentCode(act)) { if (manual) toast(act, "DocReader est à jour."); return@launch }
            MaterialAlertDialogBuilder(act)
                .setTitle("Mise à jour disponible")
                .setMessage("Une nouvelle version de DocReader (${rel.name}) est disponible.\n\n${rel.notes.take(600)}")
                .setPositiveButton("Mettre à jour") { _, _ -> download(act, scope, rel) }
                .setNegativeButton("Plus tard", null)
                .show()
        }
    }

    private fun download(act: Activity, scope: LifecycleCoroutineScope, rel: Release) {
        val bar = LinearProgressIndicator(act).apply { isIndeterminate = false; max = 100; setPadding(60, 40, 60, 20) }
        val dlg = MaterialAlertDialogBuilder(act).setTitle("Téléchargement…").setView(bar).setCancelable(false).show()
        scope.launch {
            val file = withContext(Dispatchers.IO) {
                try {
                    val dir = File(act.cacheDir, "update").apply { mkdirs(); listFiles()?.forEach { it.delete() } }
                    val out = File(dir, "DocReader.apk")
                    var url = rel.apkUrl
                    var c: HttpURLConnection
                    var hops = 0
                    while (true) {
                        c = URL(url).openConnection() as HttpURLConnection
                        c.instanceFollowRedirects = false
                        c.setRequestProperty("User-Agent", "DocReader-app")
                        c.connectTimeout = 15000; c.readTimeout = 30000
                        val code = c.responseCode
                        if (code in 300..399 && hops++ < 5) { url = c.getHeaderField("Location"); c.disconnect(); continue }
                        if (code != 200) return@withContext null
                        break
                    }
                    val total = c.contentLengthLong
                    c.inputStream.use { input ->
                        out.outputStream().use { o ->
                            val buf = ByteArray(64 * 1024)
                            var done = 0L
                            while (true) {
                                val n = input.read(buf)
                                if (n < 0) break
                                o.write(buf, 0, n)
                                done += n
                                if (total > 0) { val p = (done * 100 / total).toInt(); act.runOnUiThread { bar.progress = p } }
                            }
                        }
                    }
                    c.disconnect()
                    out
                } catch (e: Exception) { null }
            }
            dlg.dismiss()
            if (file == null) { toast(act, "Le téléchargement a échoué."); return@launch }
            install(act, file)
        }
    }

    private fun install(act: Activity, file: File) {
        if (Build.VERSION.SDK_INT >= 26 && !act.packageManager.canRequestPackageInstalls()) {
            toast(act, "Autorisez DocReader à installer des applications, puis revenez et appuyez à nouveau sur « Mettre à jour ».")
            act.startActivity(Intent(Settings.ACTION_MANAGE_UNKNOWN_APP_SOURCES, Uri.parse("package:${act.packageName}")))
            return
        }
        val u = FileProvider.getUriForFile(act, "${act.packageName}.files", file)
        val i = Intent(Intent.ACTION_VIEW).apply {
            setDataAndType(u, "application/vnd.android.package-archive")
            addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION or Intent.FLAG_ACTIVITY_NEW_TASK)
        }
        act.startActivity(i)
    }

    private fun toast(ctx: Context, m: String) = Toast.makeText(ctx, m, Toast.LENGTH_LONG).show()
}
