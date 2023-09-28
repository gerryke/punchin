import pandas as pd
import re
import openpyxl
from openpyxl.styles import Font
import tkinter as tk
from tkinter import ttk
from tkinter import filedialog
import pyperclip

# 创建一个新的工作簿
wb = openpyxl.Workbook()

# 创建一个新的工作表（假设工作表名为Sheet1）
ws = wb.active

# 定义关键词列表
subject_keywords = ["英语", "语文", "数学"]
chinese_keywords = ["默写", "阅读", "小古文"]
math_keywords = ["错题本", "培优"]
english_keywords = ["阅读", "听力"]

def generate_result():
	infname='input.xlsx'
	inputdata='Sheet1'
	df=pd.read_excel(infname,inputdata,header=None)

	# input_text = "\n".join(df[0].dropna().tolist())
	#data = input_text.split("\n")
	records = {}
	patten1 = r'(\d班\d{1,2}号?[\u4e00-\u9fa5]+|[12]班[\u4e00-\u9fa5]+)'
	patten2 = r'(\d+)班(\d+)号([^0-9\s]+)(?:\s+(.*))?'

	# 创建结构体对象列表
	student_info_list = []

	input_text = input_text_entry.get("1.0", "end-1c")
	# 将文本按行拆分成列表
	lines = input_text.splitlines()

	for line in lines:
		match = re.search(patten2, line)

		if match:
			class_num = int(match.group(1))
			student_num = int(match.group(2))
			name = match.group(3)
			subjects = match.group(4)

			if not subjects and len(name) > 3:
				subjects = name[3:]
				name = name[:3]

			student_info = {"班级": class_num, "号数": student_num, "名字": name, "学习内容": subjects, "内容字典": {subject: "" for subject in subject_keywords}}
			student_info_list.append(student_info)

	# 根据班级和号数排序结构体对象列表
	sorted_student_info = sorted(student_info_list, key=lambda x: (x["班级"], x["号数"]))

	# 解析学习内容
	for student_info in sorted_student_info:
		print("班级:", student_info["班级"])
		print("号数:", student_info["号数"])
		print("名字:", student_info["名字"])
		print("学习内容:", student_info["学习内容"])

		study_content = student_info["学习内容"]

		# 初始化学科学习内容字典
		# subject_contents = {subject: "" for subject in subject_keywords}
		subject_contents = student_info["内容字典"]

		# 使用正则表达式提取每个学科的学习内容
		for subject in subject_keywords:
		    # 构建正则表达式模式，匹配从学科关键字到下一个学科关键字之前的内容
			pattern = re.escape(subject) + r"(.*?)(?=" + "|".join(map(re.escape, subject_keywords)) + r"|$)"
			match = re.search(pattern, study_content)

			if match:
		        # 获取匹配到的内容作为学科的学习内容
				subject_content = match.group(1)
				subject_contents[subject] = subject_content
		        # 从学习内容中去掉匹配到的部分，以便下次匹配
				study_content = study_content.replace(match.group(0), "", 1)

		# 输出每个学科的学习内容
		for subject, content in subject_contents.items():
			print(f"{subject}学习内容: {content.strip()}")

		print("end of single student")

    # 清空文本框数据
	output_text.delete("1.0", "end")

	output_text.insert("end", f"X月X日\t")

	for student_info in sorted_student_info:
		output_text.insert("end", f"{student_info['号数']}\t")
	
	output_text.insert("end", f"\n\t")

	for student_info in sorted_student_info:
		output_text.insert("end", f"{student_info['名字']}\t")
	
	output_text.insert("end", f"\n")

	for subject in subject_keywords:
		output_text.insert("end", f"{subject}\t")

		for student_info in sorted_student_info:
			subject_contents = student_info["内容字典"]
			if subject in subject_contents:
				output_text.insert("end", f"{subject_contents[subject]}\t")
		output_text.insert("end", f"\n")

    # 清空表格数据
	#for row in tree.get_children():
	#	tree.delete(row)

	# 第一行，逐列写入学号
	#student_numbers = [student_info["号数"] for student_info in sorted_student_info]
	#tree.insert("", "end", values=tuple(student_numbers))


    # 在表格中显示排序后的结果
	#for student_info in sorted_student_info:
	#	tree.insert("", "end", values=(student_info["班级"], student_info["号数"], student_info["名字"], student_info["学习内容"]))

	# 写入表头
	ws.append(["班级", "号数", "名字", "学习内容"])

	# 加粗表头
	for cell in ws[1]:
	    cell.font = Font(bold=True)

	# 写入数据
	for student_info in sorted_student_info:
	    ws.append([student_info["班级"], student_info["号数"], student_info["名字"], student_info["学习内容"]])

	# 自适应列宽
	for column in ws.columns:
	    max_length = 0
	    column = [cell for cell in column]
	    for cell in column:
	        try:
	            if len(str(cell.value)) > max_length:
	                max_length = len(cell.value)
	        except:
	            pass
	    adjusted_width = (max_length + 2)
	    ws.column_dimensions[column[0].column_letter].width = adjusted_width

# 创建复制结果按钮的函数（你需要根据需要添加逻辑）
def copy_to_clipboard():
    # 获取所有表格数据并复制到剪贴板
    all_items = tree.get_children()
    all_data = [tree.item(item, "values") for item in all_items]
    clipboard_data = "\n".join(["\t".join(map(str, values)) for values in all_data])
    pyperclip.copy(clipboard_data)

# 清空表格数据的函数
def clear_tree():
	# 清空文本框数据
	output_text.delete("1.0", "end")
#    for row in tree.get_children():
#        tree.delete(row)

# 保存到Excel的函数
def save_to_excel():
	# 自适应列宽
	for column in ws.columns:
	    max_length = 0
	    column = [cell for cell in column]
	    for cell in column:
	        try:
	            if len(str(cell.value)) > max_length:
	                max_length = len(cell.value)
	        except:
	            pass
	    adjusted_width = (max_length + 2)
	    ws.column_dimensions[column[0].column_letter].width = adjusted_width

	# 保存工作簿为Excel文件
	# wb.save('output.xlsx')

# 创建主窗口
window = tk.Tk()
window.title("培优打卡排序")

# 创建输入文本框的 LabelFrame
input_frame = ttk.LabelFrame(window, text="输入文本")
input_frame.grid(row=0, column=0, padx=10, pady=10, sticky="w")

# 创建多行文本框，设置高度和宽度
input_text_entry = tk.Text(input_frame, height=10, width=60)
input_text_entry.pack(padx=10, pady=10, fill="both", expand=True)  # 填充并扩展以适应窗口大小

# 创建垂直滚动条并关联到文本框
vsb = tk.Scrollbar(input_frame, orient="vertical", command=input_text_entry.yview)
vsb.pack(side="right", fill="y")
input_text_entry.configure(yscrollcommand=vsb.set)

# 创建生成按钮
generate_button = ttk.Button(input_frame, text="生成结果", command=generate_result)
generate_button.pack(padx=10, pady=10)

# 创建表格的 LabelFrame
table_frame = ttk.LabelFrame(window, text="排序结果")
table_frame.grid(row=1, column=0, padx=10, pady=10, sticky="w")

# 创建表格来显示数据
#tree = ttk.Treeview(table_frame, columns=("班级", "号数", "名字", "学习内容"), show="headings")
#tree.heading("班级", text="班级")
#tree.heading("号数", text="号数")
#tree.heading("名字", text="名字")
#tree.heading("学习内容", text="学习内容")

# 设置表格的列宽
#tree.column("班级", width=100)
#tree.column("号数", width=100)
#tree.column("名字", width=150)
#tree.column("学习内容", width=300)

# 显示垂直滚动条
#vsb = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
#vsb.pack(side="right", fill="y")
#tree.configure(yscrollcommand=vsb.set)

# 设置表头加粗
#header_font = ('Helvetica', 12, 'bold')
#tree.tag_configure("header", font=header_font)

# 显示表格
#tree.pack(padx=10, pady=10)

# 创建复制按钮
#copy_button = ttk.Button(window, text="复制结果", command=copy_to_clipboard)
#copy_button.grid(row=2, column=0, padx=10, pady=10)

# 创建清空按钮
clear_button = ttk.Button(window, text="清空结果", command=clear_tree)
clear_button.grid(row=3, column=0, padx=10, pady=10)

# 创建保存按钮
save_button = ttk.Button(window, text="保存到Excel", command=save_to_excel)
save_button.grid(row=4, column=0, padx=10, pady=10)

# 创建文本框来显示排序结果
output_text = tk.Text(window, height=20, width=160)
output_text.grid(row=1, column=0, padx=10, pady=10, sticky="nsew")  # 使用 sticky 设置填充方式

# 创建水平滚动条并关联到文本框
#hsb_output = tk.Scrollbar(window, orient="horizontal", command=output_text.xview)
#hsb_output.grid(row=2, column=0, padx=10, sticky="ew")
#output_text.configure(xscrollcommand=hsb_output.set)

# 创建垂直滚动条并关联到文本框
#vsb_output = tk.Scrollbar(window, orient="vertical", command=output_text.yview)
#vsb_output.grid(row=1, column=1, pady=10, sticky="ns")
#output_text.configure(yscrollcommand=vsb_output.set)

# 运行GUI主循环
window.mainloop()


