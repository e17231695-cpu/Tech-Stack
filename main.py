import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
import threading

# محاولة استيراد مكتبة Ollama
try:
    import ollama
    LOCAL_AI_AVAILABLE = True
except ImportError:
    LOCAL_AI_AVAILABLE = False

# ==========================================
# 1. دوال المنطق
# ==========================================

COMMON_MISTAKES = {
    "هاذا": "هذا", "هذى": "هذه", "لاكن": "لكن", "اللذي": "الذي",
    "اللة": "الله", "انشالله": "إن شاء الله", "ان شاء الله": "إن شاء الله",
    "ايضا": "أيضاً", "اولائك": "أولئك", "ذالك": "ذلك",
    "إستخدام": "استخدام", "إستنتاج": "استنتاج", "إعتماد": "اعتماد",
    "الى": "إلى", "مساؤى": "مساوئ"
}

def fix_common_errors(text):
    if not text: return ""
    for wrong, right in COMMON_MISTAKES.items():
        text = re.sub(r'\b' + wrong + r'\b', right, text)
    text = re.sub(r'\s+([.,،؛:!؟])', r'\1', text)
    text = re.sub(r'([.,،؛:!؟])(?=[^\s])', r'\1 ', text)
    text = text.replace(',', '،')
    return text

def local_ai_rewrite(text):
    """دالة تتصل بـ Ollama المحلي"""
    if not text or len(text) < 15: return text
    
    # التعليمات للموديل
    prompt = f"""
    أنت مساعد أكاديمي خبير. قم بإعادة صياغة النص التالي ليكون بلغة عربية فصحى رصينة، 
    مع تصحيح الأخطاء الإملائية والنحوية، وبدون إضافة مقدمات أو شرح زائد.
    النص: "{text}"
    """
    
    try:
        response = ollama.chat(model='llama3.1', messages=[
            {
                'role': 'user',
                'content': prompt,
            },
        ])
        # استخراج الجواب فقط
        return response['message']['content'].strip()
    except Exception as e:
        print(f"Local AI Error: {e}")
        return text

def process_file_local(input_path, use_ai):
    folder = os.path.dirname(input_path)
    filename = os.path.basename(input_path)
    output_path = os.path.join(folder, 'تم_المعالجة_محلياً_' + filename)

    try:
        doc = Document(input_path)
        for section in doc.sections:
            section.page_height = Cm(29.7); section.page_width = Cm(21.0)
            section.left_margin = Cm(2.54); section.right_margin = Cm(2.54)

        total = len(doc.paragraphs)
        for i, para in enumerate(doc.paragraphs):
            original = para.text.strip()
            if not original: continue

            if lbl_status:
                lbl_status.config(text=f"معالجة الفقرة {i+1} من {total} (Ollama)...")

            # 1. تصحيح عادي سريع
            text = fix_common_errors(original)
            
            # 2. ذكاء اصطناعي محلي (مجاني)
            if use_ai and LOCAL_AI_AVAILABLE and len(text) > 40:
                # نستثني العناوين القصيرة جداً من الذكاء لتسريع العملية
                text = local_ai_rewrite(text)

            para.clear()
            para.add_run(text)

            # 3. التنسيق
            is_header = False
            if len(text) < 60 and not text.endswith('.'): is_header = True
            if text.startswith(("الفصل", "المبحث", "المقدمة")): is_header = True

            para.paragraph_format.bidi = True
            para.style = doc.styles['Normal']

            if is_header:
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                para.paragraph_format.line_spacing = 1.5
                for run in para.runs:
                    run.font.name = "Times New Roman"; run.font.size = Pt(16); run.font.bold = True
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
            else:
                para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                para.paragraph_format.first_line_indent = Cm(1.0)
                para.paragraph_format.line_spacing = 1.5
                for run in para.runs:
                    run.font.name = "Times New Roman"; run.font.size = Pt(14)
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')

        doc.save(output_path)
        return True, output_path
    except Exception as e:
        return False, str(e)

# ==========================================
# 2. الواجهة
# ==========================================

def start_processing():
    file_path = entry_path.get()
    use_ai = var_ai.get()

    if not file_path:
        messagebox.showwarning("تنبيه", "اختار الملف أول!"); return

    if use_ai and not LOCAL_AI_AVAILABLE:
        messagebox.showerror("خطأ", "مكتبة ollama غير مثبتة!\nتأكد من كتابة pip install ollama")
        return

    def run_thread():
        btn_run.config(state="disabled", text="جاري العمل (قد يستغرق وقتاً)...")
        success, result = process_file_local(file_path, use_ai)
        if success:
            lbl_status.config(text="تم بنجاح!", fg="green")
            messagebox.showinfo("مبروك", f"كملنا!\nالملف الجديد: {result}")
        else:
            lbl_status.config(text="فشل", fg="red")
            messagebox.showerror("خطأ", result)
        btn_run.config(state="normal", text="ابدأ المعالجة")

    threading.Thread(target=run_thread).start()

def browse_file():
    filename = filedialog.askopenfilename(filetypes=[("Word Files", "*.docx")])
    if filename:
        entry_path.delete(0, tk.END); entry_path.insert(0, filename)

root = tk.Tk()
root.title("المصحح الأكاديمي (Ollama Local)")
root.geometry("600x350")

tk.Label(root, text="المنضد الذكي (يعمل بدون إنترنت)", font=("Arial", 16, "bold")).pack(pady=10)

frame_file = tk.Frame(root); frame_file.pack(pady=5)
tk.Button(frame_file, text="اختر الملف", command=browse_file).grid(row=0, column=0, padx=5)
entry_path = tk.Entry(frame_file, width=50); entry_path.grid(row=0, column=1)

# إعدادات الذكاء المحلي
frame_ai = tk.LabelFrame(root, text="إعدادات الذكاء المحلي (Llama 3.1)", padx=10, pady=10)
frame_ai.pack(pady=10, fill="x", padx=20)

var_ai = tk.BooleanVar()
chk_ai = tk.Checkbutton(frame_ai, text="تفعيل إعادة الصياغة (يحتاج مواصفات قوية)", variable=var_ai)
chk_ai.pack(anchor="w")
tk.Label(frame_ai, text="* ملاحظة: يجب أن يكون برنامج Ollama يعمل في الخلفية", fg="red", font=("Arial", 8)).pack(anchor="w")

btn_run = tk.Button(root, text="ابدأ المعالجة", command=start_processing, bg="#FF5722", fg="white", font=("Arial", 12), height=2, width=20)
btn_run.pack(pady=20)

lbl_status = tk.Label(root, text="جاهز", fg="gray"); lbl_status.pack()

if not LOCAL_AI_AVAILABLE:
    messagebox.showwarning("تنبيه", "مكتبة ollama للبايثون غير مثبتة.")

root.mainloop()