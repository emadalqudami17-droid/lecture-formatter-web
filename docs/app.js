const DEFAULT_API_URL = "https://lecture-formatter-web.vercel.app";

const form = document.getElementById("formatterForm");
const apiUrlInput = document.getElementById("apiUrl");
const summaryModeSelect = document.getElementById("summaryMode");
const placementSelect = document.getElementById("placement");
const lectureTextArea = document.getElementById("lectureText");
const lectureFileInput = document.getElementById("lectureFile");
const strictFactsCheckbox = document.getElementById("strictFacts");
const formatBtn = document.getElementById("formatBtn");
const downloadDocxBtn = document.getElementById("downloadDocxBtn");
const checkHealthBtn = document.getElementById("checkHealthBtn");
const statusBox = document.getElementById("statusBox");
const previewBox = document.getElementById("previewBox");

const STORAGE_KEY = "lecture_formatter_vercel_api_url";

// استعادة الرابط المحفوظ أو اعتماد رابط Vercel الافتراضي مباشرة
function initApiUrl() {
  const saved = localStorage.getItem(STORAGE_KEY);
  apiUrlInput.value = (saved && saved.trim()) ? saved.trim() : DEFAULT_API_URL;
}

function getBaseApiUrl() {
  const raw = (apiUrlInput.value || DEFAULT_API_URL).trim().replace(/\/+$/, "");
  localStorage.setItem(STORAGE_KEY, raw);
  return raw;
}

function showStatus(message, type = "info") {
  statusBox.className = `status ${type}`;
  statusBox.textContent = message;
}

function setLoading(isLoading) {
  formatBtn.disabled = isLoading;
  downloadDocxBtn.disabled = isLoading;
  checkHealthBtn.disabled = isLoading;
}

function buildFormData() {
  const formData = new FormData();
  formData.append("text", lectureTextArea.value || "");
  formData.append("summary_mode", summaryModeSelect.value);
  formData.append("placement", placementSelect.value);
  formData.append("strict_facts", String(strictFactsCheckbox.checked));

  if (lectureFileInput.files && lectureFileInput.files.length > 0) {
    formData.append("file", lectureFileInput.files[0]);
  }
  return formData;
}

function validateInput() {
  const hasText = Boolean(lectureTextArea.value && lectureTextArea.value.trim());
  const hasFile = Boolean(lectureFileInput.files && lectureFileInput.files.length > 0);
  if (!hasText && !hasFile) {
    showStatus("يرجى إدخال نص المحاضرة أو اختيار ملف (.docx أو .txt) أولاً.", "error");
    return false;
  }
  return true;
}

async function parseErrorResponse(response) {
  try {
    const data = await response.json();
    return data.detail || data.message || JSON.stringify(data);
  } catch {
    return await response.text() || `خطأ HTTP رقم ${response.status}`;
  }
}

// فحص /health للتأكد من جاهزية الواجهة الخلفية على Vercel
checkHealthBtn.addEventListener("click", async () => {
  const baseUrl = getBaseApiUrl();
  setLoading(true);
  showStatus("جاري فحص الاتصال بالـ API...", "info");
  try {
    const res = await fetch(`${baseUrl}/health`, { method: "GET" });
    if (!res.ok) {
      throw new Error(await parseErrorResponse(res));
    }
    const data = await res.json();
    showStatus(`الاتصال ناجح (${baseUrl}/health):\n${JSON.stringify(data)}`, "success");
  } catch (err) {
    showStatus(`تعذر الاتصال بالـ API: ${err.message}`, "error");
  } finally {
    setLoading(false);
  }
});

// إرسال النص أو الملف لتنسيقه وعرض المعاينة
form.addEventListener("submit", async (e) => {
  e.preventDefault();
  if (!validateInput()) return;

  const baseUrl = getBaseApiUrl();
  setLoading(true);
  showStatus("جاري تنسيق المحاضرة عبر الخادم...", "info");
  previewBox.style.display = "none";

  try {
    const res = await fetch(`${baseUrl}/format`, {
      method: "POST",
      body: buildFormData(),
    });

    if (!res.ok) {
      throw new Error(await parseErrorResponse(res));
    }

    const contentType = res.headers.get("content-type") || "";
    let formattedOutput = "";

    if (contentType.includes("application/json")) {
      const data = await res.json();
      formattedOutput =
        data.formatted_text ||
        data.result ||
        data.content ||
        JSON.stringify(data, null, 2);
    } else {
      formattedOutput = await res.text();
    }

    previewBox.textContent = formattedOutput;
    previewBox.style.display = "block";
    showStatus("تم تنسيق المحاضرة بنجاح.", "success");
  } catch (err) {
    showStatus(`حدث خطأ أثناء التنسيق: ${err.message}`, "error");
  } finally {
    setLoading(false);
  }
});

// تصدير وتحميل ملف Word (.docx)
downloadDocxBtn.addEventListener("click", async () => {
  if (!validateInput()) return;

  const baseUrl = getBaseApiUrl();
  setLoading(true);
  showStatus("جاري إنشاء ملف Word (.docx) وتنزيله...", "info");

  try {
    const res = await fetch(`${baseUrl}/export-docx`, {
      method: "POST",
      body: buildFormData(),
    });

    if (!res.ok) {
      throw new Error(await parseErrorResponse(res));
    }

    const blob = await res.blob();
    const downloadUrl = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = downloadUrl;
    link.download = "formatted_lecture.docx";
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(downloadUrl);

    showStatus("تم إنشاء ملف Word (.docx) وبدء تحميله بنجاح.", "success");
  } catch (err) {
    showStatus(`حدث خطأ أثناء تصدير ملف Word: ${err.message}`, "error");
  } finally {
    setLoading(false);
  }
});

initApiUrl();
