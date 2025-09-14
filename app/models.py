from typing import List, Optional, Literal
from pydantic import BaseModel

ChartType = Literal["column", "bar", "line", "area", "pie", "scatter", "bubble"]
SlideType = Literal["cover", "catalog", "chapter", "content", "case", "trend", "summary"]

class ChartSeries(BaseModel):
    name: str
    values: List[float]

class ChartSpec(BaseModel):
    type: Optional[ChartType] = "column"
    categories: List[str] = []
    series: List[ChartSeries] = []

class PdfSnapshot(BaseModel):
    pdf_path: str                 # PDF 文件路径
    page: int                     # 0-based 页码
    # rect 单位：页面坐标（points），或给 [0-1] 归一化也行。若传 [0-1] 范围会自动按比例换算。
    rect: List[float]             # [x0, y0, x1, y1]

class ImageSpec(BaseModel):
    path: Optional[str] = None        # 直接图片路径（png/jpg）
    pdf_snapshot: Optional[PdfSnapshot] = None  # 从 PDF 截图

class SlideItem(BaseModel):
    type: Optional[SlideType] = "content"
    title: str
    subtitle: Optional[str] = None
    bullets: List[str] = []
    notes: Optional[str] = None
    detail: Optional[str] = None

    # 可视化：三选一优先级 image > chart/table
    image: Optional[ImageSpec] = None
    table: Optional[List[List[str]]] = None
    chart: Optional[ChartSpec] = None

    # 小标题：显示在可视化模块上方（表、图、图片共用）
    viz_title: Optional[str] = None

    # 视觉建议（可选）
    visual_suggestion: Optional[str] = None

class SlideDeck(BaseModel):
    topic: str
    slides: List[SlideItem]
