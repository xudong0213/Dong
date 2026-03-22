# 文书生成工具（Flask）

## 运行
1. 安装依赖：`pip install -r requirements.txt`
2. 启动服务：`python app.py`
3. 浏览器打开：`http://127.0.0.1:5000`

## 功能
- **安置款签收单**：`/signing`（手动 + Excel）
- **件袋封面（送审封面）**：`/bag`（**仅 Excel 批量**，`docxtpl` + 模板；与 `generate_words.py` 列逻辑一致）
- **费用发放单**：`/fee`（占位）

## 件袋封面模板
将「送审封面模板.docx」放到项目内：
- 路径：`assets/bag_cover_template.docx`  
（可从桌面 `批量生成\送审封面模板.docx` 复制并重命名。）

Excel 表头需包含：**件袋号、产权人/租赁人、地址、经办人、大组**（与 `data.xlsx` 一致）；「大组」列会做向下填充（`ffill`）。  
可选列与模板占位符对应：**基地标段** → `{{ dijidazu }}`；**送审日期** → `{{ songshenriqi }}`（无列或空则用生成当天）；另有 **项目名称** `{{ xiangmumingchen }}`、**内勤** `{{ neiqin }}`、**签约日期** `{{ qianyueriqi }}`。注意：模板里变量名必须与上述一致，否则 Word 中不会替换。

## 结构
- `app.py`：路由与生成逻辑
- `templates/`：页面模板
- `static/`：样式
- `assets/bag_cover_template.docx`：件袋封面 Word 模板（需自备）
