package com.myapps.docreader

import android.Manifest
import android.content.Intent
import android.content.pm.PackageManager
import android.graphics.drawable.GradientDrawable
import android.net.Uri
import android.os.Build
import android.os.Bundle
import android.os.Environment
import android.provider.MediaStore
import android.provider.Settings
import android.text.Editable
import android.text.TextWatcher
import android.view.LayoutInflater
import android.view.View
import android.view.ViewGroup
import android.widget.PopupMenu
import android.widget.Toast
import androidx.activity.result.contract.ActivityResultContracts
import androidx.appcompat.app.AppCompatActivity
import androidx.core.content.ContextCompat
import androidx.core.content.FileProvider
import androidx.lifecycle.lifecycleScope
import androidx.recyclerview.widget.LinearLayoutManager
import androidx.recyclerview.widget.RecyclerView
import com.google.android.material.chip.Chip
import com.google.android.material.tabs.TabLayout
import com.myapps.docreader.databinding.ActivityMainBinding
import com.myapps.docreader.databinding.ItemDocBinding
import kotlinx.coroutines.Dispatchers
import kotlinx.coroutines.launch
import kotlinx.coroutines.withContext
import java.io.File

class MainActivity : AppCompatActivity() {

    private lateinit var b: ActivityMainBinding
    private val adapter = DocAdapter()
    private var showAll = false
    private var filter: DocType? = null
    private var query = ""
    private var allDocs: List<Doc>? = null

    private val openDoc = registerForActivityResult(ActivityResultContracts.StartActivityForResult()) { res ->
        val u = res.data?.data ?: return@registerForActivityResult
        try {
            contentResolver.takePersistableUriPermission(u, Intent.FLAG_GRANT_READ_URI_PERMISSION or Intent.FLAG_GRANT_WRITE_URI_PERMISSION)
        } catch (_: Exception) {
            try { contentResolver.takePersistableUriPermission(u, Intent.FLAG_GRANT_READ_URI_PERMISSION) } catch (_: Exception) {}
        }
        open(Doc(u.toString(), Docs.displayName(this, u)))
    }

    private val askRead = registerForActivityResult(ActivityResultContracts.RequestPermission()) { ok ->
        if (ok) refresh(rescan = true) else toast("Permission refusée")
    }

    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        b = ActivityMainBinding.inflate(layoutInflater)
        setContentView(b.root)

        b.list.layoutManager = LinearLayoutManager(this)
        b.list.adapter = adapter

        b.btnOpen.setOnClickListener {
            val i = Intent(Intent.ACTION_OPEN_DOCUMENT).apply {
                addCategory(Intent.CATEGORY_OPENABLE)
                type = "*/*"
                addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION or Intent.FLAG_GRANT_WRITE_URI_PERMISSION or Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION)
            }
            openDoc.launch(i)
        }
        b.btnNew.setOnClickListener {
            startActivity(Intent(this, ViewerActivity::class.java).putExtra("newDoc", true))
        }

        b.tabs.addTab(b.tabs.newTab().setText("Récents"))
        b.tabs.addTab(b.tabs.newTab().setText("Tous les documents"))
        b.tabs.addOnTabSelectedListener(object : TabLayout.OnTabSelectedListener {
            override fun onTabSelected(tab: TabLayout.Tab) { showAll = tab.position == 1; refresh() }
            override fun onTabUnselected(tab: TabLayout.Tab) {}
            override fun onTabReselected(tab: TabLayout.Tab) { if (showAll) refresh(rescan = true) }
        })

        val types = listOf<DocType?>(null, DocType.PDF, DocType.WORD, DocType.EXCEL, DocType.POWERPOINT, DocType.TEXT, DocType.OTHER)
        for (t in types) {
            val c = Chip(this).apply {
                text = t?.label ?: "Tous"
                isCheckable = true
                isChecked = t == null
                setOnCheckedChangeListener { _, on -> if (on) { filter = t; render() } }
            }
            b.chips.addView(c)
        }

        b.search.addTextChangedListener(object : TextWatcher {
            override fun afterTextChanged(s: Editable?) { query = s?.toString()?.trim() ?: ""; render() }
            override fun beforeTextChanged(s: CharSequence?, a: Int, c: Int, d: Int) {}
            override fun onTextChanged(s: CharSequence?, a: Int, c: Int, d: Int) {}
        })

        b.btnPerm.setOnClickListener { requestAccess() }

        val version = try { packageManager.getPackageInfo(packageName, 0).versionName } catch (e: Exception) { "" }
        b.toolbar.menu.add(0, 1, 0, "Rechercher des mises à jour")
        b.toolbar.menu.add(0, 2, 1, "À propos")
        b.toolbar.setOnMenuItemClickListener { mi ->
            when (mi.itemId) {
                1 -> Updater.check(this, lifecycleScope, manual = true)
                2 -> com.google.android.material.dialog.MaterialAlertDialogBuilder(this)
                    .setTitle("DocReader $version")
                    .setMessage("Lecteur de documents sans publicité : PDF, Word, Excel, PowerPoint, OpenDocument, RTF, EPUB, texte.\n\nLes documents restent sur le téléphone. La seule connexion sert à vérifier les mises à jour.")
                    .setPositiveButton("OK", null).show()
            }
            true
        }
        Updater.check(this, lifecycleScope)
    }

    override fun onResume() {
        super.onResume()
        refresh(rescan = showAll && allDocs == null)
    }

    private fun hasAccess(): Boolean =
        if (Build.VERSION.SDK_INT >= 30) Environment.isExternalStorageManager()
        else ContextCompat.checkSelfPermission(this, Manifest.permission.READ_EXTERNAL_STORAGE) == PackageManager.PERMISSION_GRANTED

    private fun requestAccess() {
        if (Build.VERSION.SDK_INT >= 30) {
            try {
                startActivity(Intent(Settings.ACTION_MANAGE_APP_ALL_FILES_ACCESS_PERMISSION, Uri.parse("package:$packageName")))
            } catch (e: Exception) {
                startActivity(Intent(Settings.ACTION_MANAGE_ALL_FILES_ACCESS_PERMISSION))
            }
        } else askRead.launch(Manifest.permission.READ_EXTERNAL_STORAGE)
    }

    private fun refresh(rescan: Boolean = false) {
        if (!showAll) {
            b.permCard.visibility = View.GONE
            render()
            return
        }
        if (!hasAccess()) {
            b.permCard.visibility = View.VISIBLE
            allDocs = null
            render()
            return
        }
        b.permCard.visibility = View.GONE
        if (allDocs != null && !rescan) { render(); return }
        b.progress.visibility = View.VISIBLE
        lifecycleScope.launch {
            allDocs = withContext(Dispatchers.IO) { scan() }
            b.progress.visibility = View.GONE
            render()
        }
    }

    /** every document on the phone, newest first (MediaStore knows all files once we have access) */
    private fun scan(): List<Doc> {
        val out = ArrayList<Doc>()
        val ext = DocType.SCAN_EXT
        val where = ext.joinToString(" OR ") { "${MediaStore.Files.FileColumns.DATA} LIKE ?" }
        val args = ext.map { "%.$it" }.toTypedArray()
        val proj = arrayOf(
            MediaStore.Files.FileColumns.DATA,
            MediaStore.Files.FileColumns.SIZE,
            MediaStore.Files.FileColumns.DATE_MODIFIED,
        )
        try {
            contentResolver.query(MediaStore.Files.getContentUri("external"), proj, where, args,
                "${MediaStore.Files.FileColumns.DATE_MODIFIED} DESC")?.use { c ->
                while (c.moveToNext()) {
                    val path = c.getString(0) ?: continue
                    val f = File(path)
                    if (f.name.startsWith(".") || path.contains("/.")) continue
                    if (!f.exists()) continue
                    val parent = f.parentFile?.path?.removePrefix("/storage/emulated/0")?.ifEmpty { "/" } ?: ""
                    out.add(Doc(Uri.fromFile(f).toString(), f.name, c.getLong(1), c.getLong(2) * 1000, parent))
                }
            }
        } catch (e: Exception) { }
        return out
    }

    private fun render() {
        val src = if (showAll) (if (hasAccess()) allDocs ?: emptyList() else emptyList()) else Docs.recent(this)
        val list = src.filter { d ->
            (filter == null || DocType.of(d.name) == filter) && (query.isEmpty() || d.name.contains(query, true))
        }
        adapter.submit(list)
        b.empty.visibility = if (list.isEmpty() && b.progress.visibility != View.VISIBLE && !(showAll && !hasAccess())) View.VISIBLE else View.GONE
        b.empty.text = when {
            query.isNotEmpty() || filter != null -> "Aucun document ne correspond."
            showAll -> "Aucun document trouvé sur le téléphone."
            else -> "Aucun document récent.\nAppuyez sur « Ouvrir un fichier » ou ouvrez un document depuis WhatsApp, Gmail, Fichiers…"
        }
    }

    private fun open(d: Doc) {
        val u = Uri.parse(d.uri)
        if (u.scheme == "content") {
            // check we can still read it (permission from another app may have expired)
            val ok = try { contentResolver.openInputStream(u)?.close(); true } catch (e: Exception) { false }
            if (!ok) {
                toast("Ce fichier n'est plus accessible. Rouvrez-le avec « Ouvrir un fichier ».")
                Docs.removeRecent(this, d.uri)
                render()
                return
            }
        }
        startActivity(Intent(this, ViewerActivity::class.java).setAction(Intent.ACTION_VIEW).setData(u)
            .putExtra("name", d.name).putExtra("folder", d.folder))
    }

    private fun shareUri(d: Doc): Uri {
        val u = Uri.parse(d.uri)
        return if (u.scheme == "file") FileProvider.getUriForFile(this, "$packageName.files", File(u.path!!)) else u
    }

    private fun menuFor(v: View, d: Doc) {
        val pm = PopupMenu(this, v)
        pm.menu.add(0, 1, 0, "Partager")
        pm.menu.add(0, 2, 1, "Ouvrir avec…")
        if (!showAll) pm.menu.add(0, 3, 2, "Retirer des récents")
        pm.setOnMenuItemClickListener { mi ->
            try {
                when (mi.itemId) {
                    1 -> startActivity(Intent.createChooser(Intent(Intent.ACTION_SEND).apply {
                        type = contentResolver.getType(shareUri(d)) ?: "application/octet-stream"
                        putExtra(Intent.EXTRA_STREAM, shareUri(d))
                        addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
                    }, "Partager"))
                    2 -> startActivity(Intent.createChooser(Intent(Intent.ACTION_VIEW).apply {
                        val su = shareUri(d)
                        setDataAndType(su, contentResolver.getType(su) ?: "*/*")
                        addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
                    }, "Ouvrir avec"))
                    3 -> { Docs.removeRecent(this, d.uri); render() }
                }
            } catch (e: Exception) { toast("Action impossible") }
            true
        }
        pm.show()
    }

    private fun toast(m: String) = Toast.makeText(this, m, Toast.LENGTH_LONG).show()

    inner class DocAdapter : RecyclerView.Adapter<DocAdapter.VH>() {
        private var items: List<Doc> = emptyList()

        fun submit(l: List<Doc>) { items = l; notifyDataSetChanged() }

        inner class VH(val v: ItemDocBinding) : RecyclerView.ViewHolder(v.root)

        override fun onCreateViewHolder(parent: ViewGroup, viewType: Int) =
            VH(ItemDocBinding.inflate(LayoutInflater.from(parent.context), parent, false))

        override fun getItemCount() = items.size

        override fun onBindViewHolder(h: VH, pos: Int) {
            val d = items[pos]
            val t = DocType.of(d.name)
            h.v.badge.text = t.badge
            h.v.badge.background = GradientDrawable().apply { cornerRadius = 10f; setColor(t.color) }
            h.v.name.text = d.name
            h.v.info.text = listOf(Docs.date(d.time), Docs.human(d.size), d.folder).filter { it.isNotEmpty() }.joinToString("  ·  ")
            h.v.root.setOnClickListener { open(d) }
            h.v.more.setOnClickListener { menuFor(it, d) }
        }
    }
}
