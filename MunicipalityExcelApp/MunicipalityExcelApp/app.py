from flask import Flask, request, send_file, render_template_string
import pandas as pd
from pptx import Presentation
import os

app = Flask(__name__)

# تحديد مجلد uploads بمسار كامل وإنشاؤه تلقائياً
UPLOAD_FOLDER = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'uploads')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# HTML وCSS مضمن
HTML_PAGE = """
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Excel to PowerPoint</title>
<style>
body { font-family: Arial, sans-serif; background-color: #f5f5f5; display: flex; justify-content: center; align-items: center; height: 100vh; margin:0;}
.container { background-color: #fff; padding: 30px; border-radius: 10px; box-shadow: 0 0 15px rgba(0,0,0,0.1); text-align: center; width: 400px;}
h1 { margin-bottom: 10px; }
input[type="file"] { margin: 20px 0; }
button { background-color: #4CAF50; color: #fff; border: none; padding: 10px 20px; border-radius: 5px; cursor: pointer; }
button:hover { background-color: #45a049; }
</style>
</head>
<body>
<div class="container">
<h1>📊 Excel to PPT Converter</h1>
<p>Upload your Excel file and get PPT automatically</p>
<form action="/" method="POST" enctype="multipart/form-data">
<input type="file" name="file" accept=".xlsx,.xls" required><br>
<button type="submit">Convert to PPTX</button>
</form>
</div>
</body>
</html>
"""

@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        if 'file' not in request.files:
            return "No file uploaded"
        file = request.files['file']
        if file.filename == '':
            return "No file selected"
        
        # حفظ الملف المؤقت
        excel_path = os.path.join(UPLOAD_FOLDER, file.filename)
        file.save(excel_path)
        
        try:
            df = pd.read_excel(excel_path)
            prs = Presentation()
            
            slide.placeholders[1].text = "تم إنشاؤه تلقائيًا بواسطة Python"
            
            # إنشاء الشرائح من البيانات
            for i, row in df.iterrows():
                slide = prs.slides.add_slide(prs.slide_layouts[1])
                slide.shapes.title.text = str(row[0])
                slide.placeholders[1].text = "\n".join([f"{col}: {row[col]}" for col in df.columns])
            
            pptx_path = os.path.join(UPLOAD_FOLDER, "MyPresentation.pptx")
            prs.save(pptx_path)
            
            # تنزيل الملف مباشرة
            return send_file(pptx_path, as_attachment=True, download_name="MyPresentation.pptx")
        
        except Exception as e:
            return f"Error: {e}"
    
    return render_template_string(HTML_PAGE)

if __name__ == '__main__':
    app.run(debug=True)
