from openpyxl import Workbook

# 创建一个简单的测试Excel文件
wb = Workbook()
ws = wb.active
ws.title = "测试数据"

# 添加表头
headers = ["姓名", "年龄", "城市", "薪资"]
for col, header in enumerate(headers, 1):
    ws.cell(1, col, header)

# 添加数据
data = [
    ["张三", 25, "北京", 8000],
    ["李四", 30, "上海", 12000], 
    ["王五", 28, "深圳", 15000],
    ["赵六", 35, "广州", 18000]
]

for row, row_data in enumerate(data, 2):
    for col, value in enumerate(row_data, 1):
        ws.cell(row, col, value)

# 添加一个公式
ws.cell(6, 1, "平均薪资")
ws.cell(6, 4, "=AVERAGE(D2:D5)")

# 合并单元格作为标题
ws.merge_cells('A7:D7')
ws.cell(7, 1, "员工信息汇总表")

# 保存文件
wb.save("test_data.xlsx")
print("测试Excel文件已创建: test_data.xlsx")