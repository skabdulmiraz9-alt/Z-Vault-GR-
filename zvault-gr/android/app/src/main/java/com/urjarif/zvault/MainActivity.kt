package com.urjarif.zvault

import android.annotation.SuppressLint
import android.content.ContentValues
import android.net.Uri
import android.os.Bundle
import android.os.Environment
import android.provider.MediaStore
import android.provider.OpenableColumns
import android.webkit.JavascriptInterface
import android.webkit.WebResourceRequest
import android.webkit.WebResourceResponse
import android.webkit.WebSettings
import android.webkit.WebView
import android.webkit.WebViewClient
import androidx.activity.ComponentActivity
import androidx.activity.OnBackPressedCallback
import androidx.activity.result.contract.ActivityResultContracts
import androidx.webkit.WebViewAssetLoader
import com.chaquo.python.PyObject
import com.chaquo.python.Python
import com.chaquo.python.android.AndroidPlatform
import org.json.JSONObject
import java.io.File

class MainActivity : ComponentActivity() {
    private lateinit var web: WebView
    private lateinit var py: PyObject
    private var pickId = -1

    private val picker = registerForActivityResult(ActivityResultContracts.OpenDocument()) { uri ->
        val id = pickId
        pickId = -1
        if (id < 0) return@registerForActivityResult
        if (uri == null) { reply(id, "null"); return@registerForActivityResult }
        Thread {
            val res = try {
                JSONObject.quote(copyToCache(uri))
            } catch (e: Exception) { "null" }
            runOnUiThread { reply(id, res) }
        }.start()
    }

    @SuppressLint("SetJavaScriptEnabled")
    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)
        if (!Python.isStarted()) Python.start(AndroidPlatform(this))
        py = Python.getInstance().getModule("android_api")
        py.callAttr("init", filesDir.absolutePath, cacheDir.absolutePath)

        val loader = WebViewAssetLoader.Builder()
            .addPathHandler("/assets/", WebViewAssetLoader.AssetsPathHandler(this))
            .build()
        web = WebView(this)
        setContentView(web)
        web.setBackgroundColor(0xFF0A0B18.toInt())
        web.settings.apply {
            javaScriptEnabled = true
            domStorageEnabled = true
            cacheMode = WebSettings.LOAD_DEFAULT
            mediaPlaybackRequiresUserGesture = false
        }
        web.webViewClient = object : WebViewClient() {
            override fun shouldInterceptRequest(view: WebView, request: WebResourceRequest): WebResourceResponse? =
                loader.shouldInterceptRequest(request.url)
        }
        web.addJavascriptInterface(Bridge(), "ZVAndroid")
        web.loadUrl("https://appassets.androidplatform.net/assets/web/index.html")

        onBackPressedDispatcher.addCallback(this, object : OnBackPressedCallback(true) {
            override fun handleOnBackPressed() { finish() }
        })
    }

    private fun reply(id: Int, jsonLiteral: String) {
        web.evaluateJavascript("window.__zvCb($id,$jsonLiteral)", null)
    }

    private fun copyToCache(uri: Uri): String {
        var name = "report.xlsx"
        contentResolver.query(uri, null, null, null, null)?.use { c ->
            val i = c.getColumnIndex(OpenableColumns.DISPLAY_NAME)
            if (i >= 0 && c.moveToFirst()) name = c.getString(i) ?: name
        }
        name = name.replace(Regex("[\\\\/:*?\"<>|]"), "_")
        val dir = File(cacheDir, "uploads").apply { mkdirs() }
        val out = File(dir, name)
        contentResolver.openInputStream(uri)!!.use { ins -> out.outputStream().use { ins.copyTo(it) } }
        return out.absolutePath
    }

    private fun mimeOf(f: File) = when (f.extension.lowercase()) {
        "xlsx" -> "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        "csv" -> "text/csv"
        else -> "application/octet-stream"
    }

    private fun saveOne(f: File): String {
        val v = ContentValues().apply {
            put(MediaStore.Downloads.DISPLAY_NAME, f.name)
            put(MediaStore.Downloads.MIME_TYPE, mimeOf(f))
            put(MediaStore.Downloads.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS + "/ZVault")
        }
        val uri = contentResolver.insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, v)
            ?: throw IllegalStateException("Could not create file in Downloads")
        contentResolver.openOutputStream(uri)!!.use { o -> f.inputStream().use { it.copyTo(o) } }
        return "Downloads/ZVault/" + f.name
    }

    inner class Bridge {
        /** Calls a Python method of the Api class; the answer comes back through window.__zvCb. */
        @JavascriptInterface
        fun call(id: Int, name: String, argsJson: String) {
            Thread {
                val res = try {
                    py.callAttr("call", name, argsJson).toString()
                } catch (e: Exception) {
                    JSONObject().put("ok", false).put("msg", e.message ?: "error").toString()
                }
                runOnUiThread { reply(id, JSONObject.quote(res)) }
            }.start()
        }

        @JavascriptInterface
        fun pickFile(id: Int) {
            runOnUiThread { pickId = id; picker.launch(arrayOf("*/*")) }
        }

        /** Copies a file (or every file of a folder) from the app cache into the phone's Downloads/ZVault. */
        @JavascriptInterface
        fun saveToDownloads(id: Int, path: String) {
            Thread {
                val res = try {
                    val f = File(path)
                    val shown = if (f.isDirectory) {
                        val files = f.listFiles()!!.filter { it.isFile }
                        files.forEach { saveOne(it) }
                        "Downloads/ZVault (" + files.size + " files)"
                    } else saveOne(f)
                    JSONObject().put("ok", true).put("path", shown).toString()
                } catch (e: Exception) {
                    JSONObject().put("ok", false).put("msg", e.message ?: "save failed").toString()
                }
                runOnUiThread { reply(id, JSONObject.quote(res)) }
            }.start()
        }
    }
}
