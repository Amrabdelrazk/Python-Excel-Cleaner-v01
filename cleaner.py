import pandas as pd
import re

class ExcelCleaner:
    def __init__(self, df):
        self.df = df.copy()
        self.report = {
            "rows_removed": 0,
            "duplicates_removed": 0,
            "spaces_trimmed": 0,
            "arabic_fixed": 0,
            "dates_fixed": 0,
            "empty_cols_removed": 0,
        }

    def remove_empty_rows(self):
        initial_len = len(self.df)
        self.df.dropna(how='all', inplace=True)
        self.report["rows_removed"] += (initial_len - len(self.df))
        return self

    def remove_empty_columns(self):
        initial_cols = len(self.df.columns)
        self.df.dropna(axis=1, how='all', inplace=True)
        self.report["empty_cols_removed"] += (initial_cols - len(self.df.columns))
        return self

    def remove_duplicates(self):
        initial_len = len(self.df)
        self.df.drop_duplicates(inplace=True)
        self.report["duplicates_removed"] += (initial_len - len(self.df))
        return self

    def clean_text(self):
        for col in self.df.select_dtypes(include=['object']).columns:
            self.df[col] = self.df[col].astype(str).str.strip()
            # إزالة المسافات المتعددة
            self.df[col] = self.df[col].apply(lambda x: re.sub(r'\s+', ' ', x) if pd.notna(x) else x)
        return self

    def fix_arabic_letters(self):
        def unify_arabic(text):
            if pd.isna(text): return text
            text = str(text)
            text = text.replace('أ', 'ا').replace('إ', 'ا').replace('آ', 'ا')
            text = text.replace('ة', 'ه').replace('ى', 'ي')
            return text
        
        for col in self.df.select_dtypes(include=['object']).columns:
            self.df[col] = self.df[col].apply(unify_arabic)
        self.report["arabic_fixed"] = 1
        return self

    def format_dates(self):
        """محاولة تحويل الأعمدة اللي شكلها تاريخ لصيغة موحدة YYYY-MM-DD"""
        for col in self.df.columns:
            if self.df[col].dtype == 'object':
                try:
                    temp = pd.to_datetime(self.df[col], errors='coerce')
                    if temp.notna().sum() > len(self.df) * 0.5: # لو نص القيم تواريخ
                        self.df[col] = temp.dt.strftime('%Y-%m-%d')
                        self.report["dates_fixed"] += 1
                except:
                    pass
        return self

    def get_data(self):
        return self.df, self.report
    # في نهاية ملف cleaner.py، ضيف الدوال دي:

def convert_file(df, format_type: str):
    """تحويل الإكسيل إلى CSV أو JSON"""
    if format_type == "csv":
        return df.to_csv(index=False).encode('utf-8-sig') # utf-8-sig عشان العربي يظهر صح في الإكسيل
    elif format_type == "json":
        return df.to_json(orient="records", force_ascii=False).encode('utf-8')
    return None