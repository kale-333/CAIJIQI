"""Create an icon for 减减采集器"""
from PIL import Image, ImageDraw, ImageFont
import os

def create_icon():
    sizes = [256, 128, 64, 48, 32, 16]
    images = []
    
    for size in sizes:
        img = Image.new('RGBA', (size, size), (0, 0, 0, 0))
        draw = ImageDraw.Draw(img)
        
        # Background: rounded blue circle
        margin = max(1, size // 16)
        draw.ellipse([margin, margin, size - margin - 1, size - margin - 1], 
                     fill=(41, 128, 185), outline=(52, 152, 219), width=max(1, size//32))
        
        # Draw a magnifying glass shape (simplified)
        cx, cy = size // 2, size // 2
        r = size // 4  # radius of the glass circle
        
        # Glass circle (white, semi-transparent ring)
        glass_width = max(2, size // 16)
        draw.ellipse([cx - r, cy - r, cx + r, cy + r], 
                     outline=(255, 255, 255), width=glass_width)
        
        # Handle (diagonal line from bottom-right)
        handle_start_x = cx + int(r * 0.7)
        handle_start_y = cy + int(r * 0.7)
        handle_end_x = cx + int(r * 1.4)
        handle_end_y = cy + int(r * 1.4)
        draw.line([(handle_start_x, handle_start_y), (handle_end_x, handle_end_y)], 
                  fill=(255, 255, 255), width=max(2, size // 12))
        
        # Small "减" character in the center of the glass
        if size >= 48:
            try:
                # Try to find a Chinese font
                font_paths = [
                    r"C:\Windows\Fonts\msyh.ttc",   # Microsoft YaHei
                    r"C:\Windows\Fonts\simhei.ttf",  # SimHei
                    r"C:\Windows\Fonts\simsun.ttc",  # SimSun
                ]
                font = None
                for fp in font_paths:
                    if os.path.exists(fp):
                        font_size = max(8, size // 4)
                        font = ImageFont.truetype(fp, font_size)
                        break
                
                if font:
                    text = "减"
                    bbox = draw.textbbox((0, 0), text, font=font)
                    tw = bbox[2] - bbox[0]
                    th = bbox[3] - bbox[1]
                    tx = cx - tw // 2
                    ty = cy - th // 2 - 2
                    draw.text((tx, ty), text, fill=(255, 255, 255), font=font)
            except Exception:
                pass
        
        images.append(img)
    
    # Save as ICO
    ico_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'icon.ico')
    images[0].save(ico_path, format='ICO', sizes=[(s, s) for s in sizes], 
                   append_images=images[1:])
    print(f"Icon saved: {ico_path}")
    
    # Also save as PNG for preview
    png_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'icon.png')
    images[0].save(png_path, format='PNG')
    print(f"PNG saved: {png_path}")

if __name__ == '__main__':
    create_icon()
