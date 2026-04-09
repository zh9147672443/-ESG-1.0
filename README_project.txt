项目说明

1. data/
   放原始文件：
   - 家庭ESG数据(1).xlsx
   - Gendered Energy Poverty, Women's Health Burden, and the ESG Governance Gap(1).docx
   - 实证补充(1).docx

2. output/
   放程序输出结果：
   - workbook_inventory.xlsx
   - compare_report.xlsx
   - compare_report.txt

3. scripts/
   放后续正式处理脚本

建议流程：
step1 先运行 setup_project.py 建立项目结构
step2 把原始 Excel 和 Word 文件放进 data/
step3 再写读取和校验脚本
