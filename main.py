from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse
from pptx import Presentation
from pptx.util import Inches, Pt
import uuid, os

app = FastAPI()

@app.get("/")
def health():
    return {"status": "ok", "message": "PPT生成服务运行中"}

@app.post("/generate")
def generate_ppt(title: str = "默认标题", content: str = "默认内容"):
    try:
        # 创建PPT
        prs = Presentation()

        # 添加标题页
        slide = prs.slides.add_slide(prs.slide_layouts[0])
        slide.shapes.title.text = title
        slide.placeholders[1].text = content

        # 添加内容页
        slide2 = prs.slides.add_slide(prs.slide_layouts[1])
        slide2.shapes.title.text = "详细内容"
        slide2.placeholders[1].text = content

        # 保存文件
        filename = f"/tmp/{uuid.uuid4().hex}.pptx"
        prs.save(filename)

        return FileResponse(
            filename,
            media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            filename="generated.pptx"
        )
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))
