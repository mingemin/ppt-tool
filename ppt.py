import streamlit as st
from pptx import Presentation
from pptx.util import Inches
import io

# 设置网页标题
st.title("🚀 开发贴图：批量图片转PPT工具")

# 1. 文件上传组件 (支持多选)
uploaded_files = st.file_uploader("请选择要上传的图片", type=['png', 'jpg', 'jpeg'], accept_multiple_files=True)

if uploaded_files:
    st.success(f"已选中 {len(uploaded_files)} 张图片")

    # 2. 按钮触发生成逻辑
    if st.button("开始生成 PPT"):
        prs = Presentation()

        for uploaded_file in uploaded_files:
            # 为每张图片添加一页幻灯片 (使用空白布局)
            slide_layout = prs.slide_layouts[6]
            slide = prs.slides.add_slide(slide_layout)

            # 将上传的文件流转为图片插入
            img_stream = io.BytesIO(uploaded_file.getvalue())

            # 设置图片位置（这里默认铺满或居中，可根据需求调整）
            # 这里的单位是 Inches (英寸)
            left = top = Inches(0.5)
            width = Inches(9)  # 标准 16:9 比例下大约 10 英寸宽

            slide.shapes.add_picture(img_stream, left, top, width=width)

        # 3. 将生成的 PPT 保存到内存流中，方便下载
        binary_output = io.BytesIO()
        prs.save(binary_output)

        st.download_button(
            label="🎉 点击下载 PPT 文件",
            data=binary_output.getvalue(),
            file_name="automatic_screenshots.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )

        #