#批量修改Office内容


1、安装python

2、安装支持库pip install openpyxl python-docx        pip install openpyxl.提示缺少哪个库安装即可

3、首先自行创建一个xlsx文件，首行A列写“文件路径”B列写“查找内容”C列写“替换内容”。然后以下每行按上述要求与待修改文件适配即可。

4、运行方法：CMD里：例如输入：python batch_replace_docx.py

5、说明：batch_replace.py支持doc、docx、xls、xlsx，如果此脚本出现问题，再使用其它两个单独功能的脚本（batch_replace_docx.py支持doc、docx；batch_replace_xlsx.py支持xls、xlsx）
