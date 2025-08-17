import tkinter as tk
from tkinter import messagebox
import random, time
import openpyxl

# ==============================
# بنك الأسئلة
# ==============================
questions_bank = [
    {"question": "ما عاصمة مصر؟", "options": ["القاهرة", "الإسكندرية", "المنصورة", "الأقصر"], "answer": "القاهرة"},
    {"question": "كم عدد أركان الإسلام؟", "options": ["3", "4", "5", "6"], "answer": "5"},
    {"question": "من مؤلف كتاب نهج البلاغة؟", "options": ["علي بن أبي طالب", "الشريف الرضي", "الخليل بن أحمد", "الجاحظ"], "answer": "الشريف الرضي"},
    {"question": "أطول نهر في العالم هو؟", "options": ["الأمازون", "النيجر", "الدانوب", "النيل"], "answer": "النيل"},
    {"question": "كم عدد سور القرآن الكريم؟", "options": ["114", "112", "110", "120"], "answer": "114"},
    {"question": "من واضع علم النحو؟", "options": ["سيبويه", "الخليل بن أحمد", "الكسائي", "ابن مالك"], "answer": "سيبويه"}
]

# ==============================
# الإعدادات
# ==============================
TOTAL_QUESTIONS = 4   # عدد الأسئلة في كل اختبار
EXAM_TIME = 60        # الوقت بالثواني (هنا دقيقة واحدة)

# ==============================
# البرنامج
# ==============================
class QuizApp:
    def __init__(self, root, student_name):
        self.root = root
        self.root.title("اختبار إلكتروني")
        self.root.geometry("650x450")
        self.root.config(bg="#f8f8f8")

        self.student_name = student_name

        # اختيار أسئلة عشوائية
        self.questions = random.sample(questions_bank, TOTAL_QUESTIONS)
        for q in self.questions:
            random.shuffle(q["options"])  # ترتيب مختلف للإجابات

        self.q_no = 0
        self.score = 0
        self.selected_option = tk.StringVar()
        self.start_time = time.time()

        self.create_widgets()
        self.display_question()
        self.update_timer()

    def create_widgets(self):
        self.title_lbl = tk.Label(self.root, text="الاختبار الإلكتروني",
                                  font=("Arial", 20, "bold"), bg="#f8f8f8", fg="#2c3e50")
        self.title_lbl.pack(pady=10)

        self.timer_lbl = tk.Label(self.root, text="", font=("Arial", 12, "bold"),
                                  bg="#f8f8f8", fg="red")
        self.timer_lbl.pack(pady=5)

        self.question_lbl = tk.Label(self.root, text="", wraplength=500, justify="right",
                                     font=("Arial", 14), bg="#f8f8f8", fg="#000")
        self.question_lbl.pack(pady=20)

        self.radio_buttons = []
        for i in range(4):
            rb = tk.Radiobutton(self.root, text="", variable=self.selected_option,
                                value="", font=("Arial", 12),
                                bg="#f8f8f8", anchor="w", padx=10)
            rb.pack(fill="x", pady=5)
            self.radio_buttons.append(rb)

        self.next_btn = tk.Button(self.root, text="التالي", command=self.next_question,
                                  font=("Arial", 12, "bold"), bg="#3498db", fg="white",
                                  relief="flat", padx=20, pady=5)
        self.next_btn.pack(pady=20)

    def display_question(self):
        self.selected_option.set(None)
        q = self.questions[self.q_no]
        self.question_lbl.config(text=f"س{self.q_no+1}: {q['question']}")

        for i, option in enumerate(q['options']):
            self.radio_buttons[i].config(text=option, value=option)

    def next_question(self):
        selected = self.selected_option.get()
        if not selected:
            messagebox.showwarning("تحذير", "من فضلك اختر إجابة أولاً!")
            return

        if selected == self.questions[self.q_no]['answer']:
            self.score += 1

        self.q_no += 1
        if self.q_no < len(self.questions):
            self.display_question()
        else:
            self.show_result()

    def update_timer(self):
        elapsed = int(time.time() - self.start_time)
        remaining = EXAM_TIME - elapsed

        mins, secs = divmod(remaining, 60)
        self.timer_lbl.config(text=f"الوقت المتبقي: {mins:02}:{secs:02}")

        if remaining <= 0:
            self.show_result()
        else:
            self.root.after(1000, self.update_timer)

    def show_result(self):
        messagebox.showinfo("النتيجة", f"{self.student_name} حصل على {self.score} من {len(self.questions)}")
        self.save_result()
        self.root.destroy()

    def save_result(self):
        try:
            # فتح ملف النتائج أو إنشاؤه
            file_name = "quiz_results.xlsx"
            try:
                wb = openpyxl.load_workbook(file_name)
                sheet = wb.active
            except FileNotFoundError:
                wb = openpyxl.Workbook()
                sheet = wb.active
                sheet.append(["الاسم", "الدرجة", "من", "الوقت (ثواني)"])

            elapsed_time = int(time.time() - self.start_time)
            sheet.append([self.student_name, self.score, len(self.questions), elapsed_time])
            wb.save(file_name)
        except Exception as e:
            print("خطأ في حفظ النتيجة:", e)

# ==============================
# شاشة إدخال الاسم
# ==============================
def start_quiz():
    name = name_entry.get().strip()
    if not name:
        messagebox.showwarning("تنبيه", "من فضلك أدخل اسمك أولاً")
        return
    start_window.destroy()
    root = tk.Tk()
    app = QuizApp(root, name)
    root.mainloop()

start_window = tk.Tk()
start_window.title("بداية الاختبار")
start_window.geometry("400x200")
start_window.config(bg="#ecf0f1")

welcome_lbl = tk.Label(start_window, text="مرحبًا بك في الاختبار الإلكتروني", 
                       font=("Arial", 16, "bold"), bg="#ecf0f1", fg="#2c3e50")
welcome_lbl.pack(pady=20)

name_lbl = tk.Label(start_window, text="أدخل اسمك:", font=("Arial", 12), bg="#ecf0f1")
name_lbl.pack(pady=5)

name_entry = tk.Entry(start_window, font=("Arial", 12))
name_entry.pack(pady=5)

start_btn = tk.Button(start_window, text="ابدأ الاختبار", command=start_quiz,
                      font=("Arial", 12, "bold"), bg="#27ae60", fg="white", padx=15, pady=5)
start_btn.pack(pady=20)

start_window.mainloop()
