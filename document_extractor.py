import os
import re
import fitz  # PyMuPDF
import email
from email import policy
import pandas as pd
import customtkinter as ctk
from tkinter import filedialog, messagebox
from datetime import datetime

class DocumentParser:
    """Парсер для извлечения реквизитов из документов"""
    
    @staticmethod
    def extract_inn(text):
        """Извлечение ИНН (10 или 12 цифр)"""
        patterns = [
            r'ИНН[:\s]*(\d{10}|\d{12})',
            r'ИНН\s*КПП[:\s]*\d{9}[\s/]*ИНН[:\s]*(\d{10}|\d{12})',
        ]
        for pattern in patterns:
            match = re.search(pattern, text)
            if match:
                return match.group(1)
        return None
    
    @staticmethod
    def extract_sum(text):
        """Извлечение суммы с валютой"""
        patterns = [
            r'(\d{1,3}(?:\s\d{3})*(?:[.,]\d{2})?)\s*(?:руб\.?|₽|RUB)',
            r'Итого[:\s]*(\d{1,3}(?:\s\d{3})*(?:[.,]\d{2})?)',
            r'К оплате[:\s]*(\d{1,3}(?:\s\d{3})*(?:[.,]\d{2})?)',
            r'Сумма[:\s]*(\d{1,3}(?:\s\d{3})*(?:[.,]\d{2})?)',
        ]
        for pattern in patterns:
            match = re.search(pattern, text, re.IGNORECASE)
            if match:
                return match.group(1).replace(' ', '').replace(',', '.')
        return None
    
    @staticmethod
    def extract_date(text):
        """Извлечение даты в формате ДД.ММ.ГГГГ"""
        pattern = r'(\d{2}\.\d{2}\.\d{4})'
        match = re.search(pattern, text)
        if match:
            return match.group(1)
        return None
    
    @staticmethod
    def extract_company(text):
        """Извлечение названия организации"""
        patterns = [
            r'((?:ООО|АО|ЗАО|ОАО|ПАО|ИП)[\s«"][^,;\n]{3,50}[»"]?)',
            r'Покупатель[:\s]+([^,\n]{5,50})',
            r'Поставщик[:\s]+([^,\n]{5,50})',
        ]
        for pattern in patterns:
            match = re.search(pattern, text)
            if match:
                return match.group(1).strip()
        return None

class FileProcessor:
    """Обработчик различных форматов файлов"""
    
    @staticmethod
    def extract_text_from_pdf(file_path):
        """Извлечение текста из PDF"""
        try:
            doc = fitz.open(file_path)
            text = ""
            for page in doc:
                text += page.get_text()
            doc.close()
            return text
        except Exception as e:
            print(f"Ошибка при чтении PDF {file_path}: {e}")
            return ""
    
    @staticmethod
    def extract_text_from_eml(file_path):
        """Извлечение текста из EML"""
        try:
            with open(file_path, 'rb') as f:
                msg = email.message_from_binary_file(f, policy=policy.default)
            
            text = ""
            if msg.is_multipart():
                for part in msg.walk():
                    if part.get_content_type() == "text/plain":
                        text += part.get_content()
                    elif part.get_content_type() == "text/html":
                        # Простое удаление HTML-тегов
                        html = part.get_content()
                        text += re.sub('<[^<]+?>', '', html)
            else:
                text = msg.get_content()
            
            return text
        except Exception as e:
            print(f"Ошибка при чтении EML {file_path}: {e}")
            return ""
    
    @staticmethod
    def extract_text_from_txt(file_path):
        """Чтение TXT файла"""
        try:
            with open(file_path, 'r', encoding='utf-8') as f:
                return f.read()
        except:
            try:
                with open(file_path, 'r', encoding='cp1251') as f:
                    return f.read()
            except Exception as e:
                print(f"Ошибка при чтении TXT {file_path}: {e}")
                return ""

class DocumentExtractorApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        
        self.title("Экстрактор документов - Извлечение реквизитов")
        self.geometry("900x600")
        
        # Настройка сетки
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)
        
        # Заголовок
        self.header = ctk.CTkLabel(
            self, 
            text="📄 Экстрактор реквизитов из документов",
            font=ctk.CTkFont(size=20, weight="bold")
        )
        self.header.grid(row=0, column=0, padx=20, pady=20)
        
        # Панель управления
        self.control_frame = ctk.CTkFrame(self)
        self.control_frame.grid(row=1, column=0, padx=20, pady=10, sticky="ew")
        self.control_frame.grid_columnconfigure(1, weight=1)
        
        self.folder_label = ctk.CTkLabel(self.control_frame, text="Папка не выбрана")
        self.folder_label.grid(row=0, column=0, padx=10, pady=10, sticky="w")
        
        self.select_btn = ctk.CTkButton(
            self.control_frame, 
            text="Выбрать папку",
            command=self.select_folder
        )
        self.select_btn.grid(row=0, column=1, padx=10, pady=10, sticky="e")
        
        self.process_btn = ctk.CTkButton(
            self.control_frame,
            text="Обработать",
            command=self.process_files,
            state="disabled"
        )
        self.process_btn.grid(row=0, column=2, padx=10, pady=10)
        
        self.export_btn = ctk.CTkButton(
            self.control_frame,
            text="Экспорт в Excel",
            command=self.export_to_excel,
            state="disabled"
        )
        self.export_btn.grid(row=0, column=3, padx=10, pady=10)
        
        # Таблица результатов
        self.result_frame = ctk.CTkFrame(self)
        self.result_frame.grid(row=2, column=0, padx=20, pady=10, sticky="nsew")
        self.result_frame.grid_columnconfigure(0, weight=1)
        self.result_frame.grid_rowconfigure(0, weight=1)
        
        self.result_text = ctk.CTkTextbox(self.result_frame, wrap="none")
        self.result_text.grid(row=0, column=0, sticky="nsew", padx=5, pady=5)
        
        # Статус бар
        self.status_label = ctk.CTkLabel(self, text="Готов к работе", anchor="w")
        self.status_label.grid(row=3, column=0, padx=20, pady=10, sticky="ew")
        
        self.selected_folder = None
        self.results = []
        self.parser = DocumentParser()
        self.processor = FileProcessor()
    
    def select_folder(self):
        """Выбор папки для обработки"""
        folder = filedialog.askdirectory(title="Выберите папку с документами")
        if folder:
            self.selected_folder = folder
            self.folder_label.configure(text=f"Папка: {os.path.basename(folder)}")
            self.process_btn.configure(state="normal")
            self.status_label.configure(text=f"Выбрана папка: {folder}")
    
    def process_files(self):
        """Обработка файлов в выбранной папке"""
        if not self.selected_folder:
            return
        
        self.results = []
        self.result_text.delete("1.0", "end")
        self.status_label.configure(text="Обработка файлов...")
        self.update()
        
        files_processed = 0
        
        for filename in os.listdir(self.selected_folder):
            file_path = os.path.join(self.selected_folder, filename)
            
            if not os.path.isfile(file_path):
                continue
            
            ext = os.path.splitext(filename)[1].lower()
            text = ""
            
            # Извлечение текста в зависимости от формата
            if ext == '.pdf':
                text = self.processor.extract_text_from_pdf(file_path)
            elif ext == '.eml':
                text = self.processor.extract_text_from_eml(file_path)
            elif ext in ['.txt', '.csv']:
                text = self.processor.extract_text_from_txt(file_path)
            else:
                continue
            
            if text:
                # Извлечение реквизитов
                inn = self.parser.extract_inn(text)
                company = self.parser.extract_company(text)
                summa = self.parser.extract_sum(text)
                date = self.parser.extract_date(text)
                
                self.results.append({
                    'Файл': filename,
                    'ИНН': inn or 'Не найдено',
                    'Организация': company or 'Не найдено',
                    'Сумма': summa or 'Не найдено',
                    'Дата': date or 'Не найдено'
                })
                
                files_processed += 1
                self.status_label.configure(text=f"Обработано файлов: {files_processed}")
                self.update()
        
        # Отображение результатов
        if self.results:
            self.display_results()
            self.export_btn.configure(state="normal")
            self.status_label.configure(text=f"✅ Обработка завершена. Найдено реквизитов в {files_processed} файлах")
        else:
            self.result_text.insert("1.0", "Не удалось извлечь данные из файлов")
            self.status_label.configure(text="❌ Данные не найдены")
    
    def display_results(self):
        """Отображение результатов в текстовом поле"""
        output = "Результаты обработки:\n" + "="*80 + "\n\n"
        
        for result in self.results:
            output += f"Файл: {result['Файл']}\n"
            output += f"  ИНН: {result['ИНН']}\n"
            output += f"  Организация: {result['Организация']}\n"
            output += f"  Сумма: {result['Сумма']}\n"
            output += f"  Дата: {result['Дата']}\n"
            output += "-"*80 + "\n"
        
        self.result_text.insert("1.0", output)
    
    def export_to_excel(self):
        """Экспорт результатов в Excel"""
        if not self.results:
            messagebox.showwarning("Предупреждение", "Нет данных для экспорта")
            return
        
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            title="Сохранить результаты"
        )
        
        if file_path:
            try:
                df = pd.DataFrame(self.results)
                df.to_excel(file_path, index=False)
                messagebox.showinfo("Успех", f"Результаты сохранены в:\n{file_path}")
                self.status_label.configure(text=f"✅ Экспорт завершен: {file_path}")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось сохранить файл:\n{str(e)}")

if __name__ == "__main__":
    app = DocumentExtractorApp()
    app.mainloop()
