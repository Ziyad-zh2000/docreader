package com.myapps.docreader

import android.content.Context
import android.net.Uri
import android.provider.OpenableColumns
import org.json.JSONArray
import org.json.JSONObject
import java.io.File
import java.text.DateFormat
import java.util.Date

/** One document in a list (recent files or files found on the phone). */
data class Doc(
    val uri: String,
    val name: String,
    val size: Long = -1,
    val time: Long = 0,
    val folder: String = "",
)

enum class DocType(val label: String, val color: Int, val badge: String) {
    PDF("PDF", 0xFFD93025.toInt(), "PDF"),
    WORD("Word", 0xFF2B579A.toInt(), "W"),
    EXCEL("Excel", 0xFF217346.toInt(), "X"),
    POWERPOINT("PowerPoint", 0xFFD24726.toInt(), "P"),
    TEXT("Texte", 0xFF605E5C.toInt(), "TXT"),
    OTHER("Autres", 0xFF8764B8.toInt(), "DOC");

    companion object {
        fun of(name: String): DocType = when (name.substringAfterLast('.', "").lowercase()) {
            "pdf" -> PDF
            "doc", "docx", "docm", "dot", "dotx", "odt", "rtf", "wps" -> WORD
            "xls", "xlsx", "xlsm", "xlsb", "xlt", "xltx", "ods", "csv", "tsv", "et" -> EXCEL
            "ppt", "pptx", "pptm", "pps", "ppsx", "pot", "potx", "odp", "dps" -> POWERPOINT
            "txt", "md", "log", "json", "xml", "html", "htm", "ini", "cfg", "conf", "yml", "yaml", "srt", "vtt" -> TEXT
            else -> OTHER
        }

        /** extensions listed in "Tous les documents" */
        val SCAN_EXT = setOf(
            "pdf", "doc", "docx", "docm", "dotx", "odt", "rtf",
            "xls", "xlsx", "xlsm", "ods", "csv",
            "ppt", "pptx", "ppsx", "odp",
            "txt", "md", "epub",
        )
    }
}

object Docs {
    private const val PREFS = "docs"
    private const val KEY_RECENT = "recent"
    private const val MAX_RECENT = 60

    fun recent(ctx: Context): List<Doc> {
        val raw = ctx.getSharedPreferences(PREFS, Context.MODE_PRIVATE).getString(KEY_RECENT, "[]") ?: "[]"
        val arr = try { JSONArray(raw) } catch (e: Exception) { JSONArray() }
        return (0 until arr.length()).mapNotNull { i ->
            val o = arr.optJSONObject(i) ?: return@mapNotNull null
            Doc(o.optString("uri"), o.optString("name"), o.optLong("size", -1), o.optLong("time"), o.optString("folder"))
        }
    }

    private fun saveRecent(ctx: Context, list: List<Doc>) {
        val arr = JSONArray()
        list.take(MAX_RECENT).forEach {
            arr.put(JSONObject().put("uri", it.uri).put("name", it.name).put("size", it.size).put("time", it.time).put("folder", it.folder))
        }
        ctx.getSharedPreferences(PREFS, Context.MODE_PRIVATE).edit().putString(KEY_RECENT, arr.toString()).apply()
    }

    fun addRecent(ctx: Context, doc: Doc) {
        val list = recent(ctx).filter { it.uri != doc.uri }.toMutableList()
        list.add(0, doc.copy(time = System.currentTimeMillis()))
        saveRecent(ctx, list)
    }

    fun removeRecent(ctx: Context, uri: String) {
        saveRecent(ctx, recent(ctx).filter { it.uri != uri })
    }

    fun displayName(ctx: Context, uri: Uri): String {
        if (uri.scheme == "file") return File(uri.path ?: "").name
        try {
            ctx.contentResolver.query(uri, arrayOf(OpenableColumns.DISPLAY_NAME), null, null, null)?.use { c ->
                if (c.moveToFirst()) {
                    val n = c.getString(0)
                    if (!n.isNullOrBlank()) return n
                }
            }
        } catch (_: Exception) {}
        return Uri.decode(uri.lastPathSegment ?: "document").substringAfterLast('/')
    }

    fun size(ctx: Context, uri: Uri): Long {
        if (uri.scheme == "file") return File(uri.path ?: "").length()
        try {
            ctx.contentResolver.query(uri, arrayOf(OpenableColumns.SIZE), null, null, null)?.use { c ->
                if (c.moveToFirst() && !c.isNull(0)) return c.getLong(0)
            }
        } catch (_: Exception) {}
        return -1
    }

    fun human(size: Long): String = when {
        size < 0 -> ""
        size < 1024 -> "$size o"
        size < 1024 * 1024 -> String.format("%.0f Ko", size / 1024.0)
        else -> String.format("%.1f Mo", size / 1024.0 / 1024.0)
    }

    fun date(t: Long): String = if (t <= 0) "" else DateFormat.getDateInstance(DateFormat.MEDIUM).format(Date(t))

    /** an extension the web viewer can use when the source gives none */
    fun extForMime(mime: String?): String = when (mime) {
        "application/pdf" -> "pdf"
        "application/msword" -> "doc"
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document" -> "docx"
        "application/vnd.ms-excel" -> "xls"
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" -> "xlsx"
        "application/vnd.ms-powerpoint" -> "ppt"
        "application/vnd.openxmlformats-officedocument.presentationml.presentation" -> "pptx"
        "application/vnd.oasis.opendocument.text" -> "odt"
        "application/vnd.oasis.opendocument.spreadsheet" -> "ods"
        "application/vnd.oasis.opendocument.presentation" -> "odp"
        "application/rtf", "text/rtf" -> "rtf"
        "text/csv" -> "csv"
        "text/html" -> "html"
        "application/epub+zip" -> "epub"
        "text/plain" -> "txt"
        else -> ""
    }
}
