import pandas as pd
from datetime import datetime, timedelta
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
import os

# 艾宾浩斯记忆法间隔天数（单位：天）
EBBINGHAUS_INTERVALS = [1, 2, 4, 7, 15, 30, 60, 120]

def translate_to_chinese(word, subject):
    """
    翻译单词为中文
    这里使用 baoyu-translate，实际需要调用翻译API
    """
    # TODO: 调用 baoyu-translate API
    # 示例返回
    if subject == "英语":
        # 模拟翻译结果
        translations = {
            "apple": "苹果",
            "cat": "猫",
            "dog": "狗"
        }
        return translations.get(word.lower(), word)
    return word

def get_excel_file(subject):
    """根据科目获取对应的Excel文件名"""
    files = {
        "语文": "chinese_words.xlsx",
        "数学": "math_words.xlsx",
        "英语": "english_words.xlsx"
    }
    return files.get(subject, "words.xlsx")

def init_excel(file_path, subject):
    """初始化Excel文件（如果不存在）"""
    if not os.path.exists(file_path):
        df = pd.DataFrame(columns=[
            '单词', '翻译', '科目', '首次记录日期', '最后错误日期',
            '错误次数', '下次复习日期', '复习日期记录'
        ])
        df.to_excel(file_path, index=False)
        
        # 格式化Excel
        wb = openpyxl.load_workbook(file_path)
        ws = wb.active
        
        # 设置列宽
        ws.column_dimensions['A'].width = 20  # 单词
        ws.column_dimensions['B'].width = 20  # 翻译
        ws.column_dimensions['C'].width = 10  # 科目
        ws.column_dimensions['D'].width = 15  # 首次记录日期
        ws.column_dimensions['E'].width = 15  # 最后错误日期
        ws.column_dimensions['F'].width = 10  # 错误次数
        ws.column_dimensions['G'].width = 15  # 下次复习日期
        ws.column_dimensions['H'].width = 50  # 复习日期记录
        
        wb.save(file_path)

def calculate_review_dates(first_record_date, error_count):
    """
    根据艾宾浩斯记忆法计算复习日期
    每次错误后重新计算复习计划
    """
    if isinstance(first_record_date, str):
        first_record_date = datetime.strptime(first_record_date, "%Y-%m-%d")
    
    review_dates = []
    base_date = first_record_date
    
    for i, interval in enumerate(EBBINGHAUS_INTERVALS[:error_count+1]):
        review_date = base_date + timedelta(days=interval)
        review_dates.append(review_date.strftime("%Y-%m-%d"))
    
    # 下次复习日期 = 最后一个复习日期
    next_review = review_dates[-1] if review_dates else first_record_date.strftime("%Y-%m-%d")
    
    return review_dates, next_review

def process_word_entry(word, subject):
    """
    处理单个词条的录入
    """
    # 1. 判断科目
    if subject not in ["语文", "数学", "英语"]:
        return {"error": f"不支持科目 '{subject}'，仅支持：语文、数学、英语"}
    
    # 2. 获取Excel文件
    excel_file = get_excel_file(subject)
    init_excel(excel_file, subject)
    
    # 3. 读取现有数据
    df = pd.read_excel(excel_file)
    
    # 4. 处理翻译（仅英语需要）
    translation = word
    if subject == "英语":
        translation = translate_to_chinese(word, subject)
    
    today = datetime.now().strftime("%Y-%m-%d")
    
    # 5. 判断单词是否存在
    existing = df[df['单词'] == word]
    
    if not existing.empty:
        # 存在：更新记录
        idx = existing.index[0]
        error_count = df.loc[idx, '错误次数'] + 1
        df.loc[idx, '最后错误日期'] = today
        df.loc[idx, '错误次数'] = error_count
        
        # 重新计算复习日期
        first_date = df.loc[idx, '首次记录日期']
        review_dates, next_review = calculate_review_dates(first_date, error_count)
        
        df.loc[idx, '下次复习日期'] = next_review
        # 更新复习日期记录（追加）
        old_reviews = str(df.loc[idx, '复习日期记录']) if pd.notna(df.loc[idx, '复习日期记录']) else ""
        new_reviews = f"{old_reviews};{','.join(review_dates)}" if old_reviews else ','.join(review_dates)
        df.loc[idx, '复习日期记录'] = new_reviews
        
        action = "更新"
        message = f"✅ 单词「{word}」已更新\n错误次数：{error_count}\n下次复习：{next_review}"
        
    else:
        # 不存在：新增记录
        review_dates, next_review = calculate_review_dates(datetime.now(), 1)
        
        new_row = pd.DataFrame([{
            '单词': word,
            '翻译': translation,
            '科目': subject,
            '首次记录日期': today,
            '最后错误日期': today,
            '错误次数': 1,
            '下次复习日期': next_review,
            '复习日期记录': ','.join(review_dates)
        }])
        
        df = pd.concat([df, new_row], ignore_index=True)
        action = "新增"
        message = f"✅ 单词「{word}」已新增\n首次记录：{today}\n下次复习：{next_review}"
    
    # 6. 写入Excel
    df.to_excel(excel_file, index=False)
    
    # 7. 格式化Excel（美化）
    format_excel(excel_file)
    
    return {
        "success": True,
        "action": action,
        "word": word,
        "subject": subject,
        "translation": translation,
        "next_review": next_review,
        "message": message
    }

def format_excel(excel_file):
    """格式化Excel文件样式"""
    try:
        wb = openpyxl.load_workbook(excel_file)
        ws = wb.active
        
        # 设置表头样式
        header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        
        # 设置数据区域样式
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for cell in row:
                cell.alignment = Alignment(horizontal="left", vertical="center")
        
        # 自动调整行高
        for row in ws.iter_rows():
            ws.row_dimensions[row[0].row].height = 20
        
        wb.save(excel_file)
    except Exception as e:
        print(f"格式化Excel时出错: {e}")

def batch_process_words(words_list, subject):
    """
    批量处理多个词条
    words_list: [{"word": "apple"}, ...] 或 ["apple", "cat"]
    """
    results = []
    for item in words_list:
        if isinstance(item, str):
            word = item
        else:
            word = item.get("word", "")
        
        if word:
            result = process_word_entry(word, subject)
            results.append(result)
    
    return results

# ========== OpenClaw 技能入口函数 ==========

def run(word, subject="英语"):
    """
    主入口函数 - OpenClaw 调用此函数
    """
    result = process_word_entry(word, subject)
    return result.get("message", "处理完成")

def run_batch(words, subject="英语"):
    """
    批量处理入口
    """
    results = batch_process_words(words, subject)
    messages = [r.get("message") for r in results]
    return "\n".join(messages)


# ========== 测试示例 ==========
if __name__ == "__main__":
    # 测试单个单词
    print(run("apple", "英语"))
    print(run("猫", "语文"))
    print(run("apple", "英语"))  # 再次录入，测试更新
    
    # 测试批量
    # print(run_batch(["dog", "cat", "bird"], "英语"))