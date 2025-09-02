from PIL import Image

def resize_width_keep_ratio(input_path: str, output_path: str, target_width: int = 750):
    """
    将 input_path 指定的图片宽度调整为 target_width，
    高度按原始宽高比等比例缩放，并保存为 output_path。
    """
    img = Image.open(input_path)
    orig_w, orig_h = img.size

    # 计算新的高度
    new_h = int(orig_h * target_width / orig_w)

    # 选择合适的重采样滤镜
    try:
        resample_filter = Image.Resampling.LANCZOS  # Pillow 9.1.0+
    except AttributeError:
        resample_filter = Image.LANCZOS            # 兼容旧版本

    # 执行缩放
    resized = img.resize((target_width, new_h), resample_filter)

    # 保存结果
    resized.save(output_path)
    print(f"已将图片宽度调整为 {target_width}px，高度调整为 {new_h}px，保存至：{output_path}")


if __name__ == "__main__":
    # Windows 路径示例：使用原始字符串避免手动转义
    resize_width_keep_ratio(
        r"C:\Users\jiale\Desktop\2801ecdadb55878d219a4812b08df5f.jpg",
        r"C:\Users\jiale\Desktop\1.jpg",
        750
    )
