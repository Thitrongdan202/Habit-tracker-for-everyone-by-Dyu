"""
design_tokens.py — Catppuccin-inspired Layered Design Token System for v6.0 Next-Gen UI (#121-#130).

Every theme defines 7+ layered design tokens inspired by Catppuccin Latte (light cozy) &
Catppuccin Mocha/Macchiato (dark cozy #127 Fennec Fox):
  - canvas_tint    : subtle page/wallpaper tint
  - card_bg        : primary floating card surface
  - card_elevated  : elevated pill/button/header surface
  - border_subtle  : crisp 1px modern card hairline
  - accent_primary : active tab, primary accent & focus ring
  - accent_soft    : soft tinted badge/highlight fill
  - text_primary   : high-contrast primary typography (>= 4.5:1 WCAG AA guaranteed!)
  - text_muted     : secondary metadata typography (>= 4.5:1 WCAG AA guaranteed!)
  - on_accent      : crisp text/icon color on accent_primary (>= 4.5:1 WCAG AA guaranteed!)
  - heatmap_5      : 5-step GitHub-style 365-day discipline heatmap ramp [0%, 1-24%, 25-49%, 50-74%, 75-100%]
"""
from __future__ import annotations

from dataclasses import dataclass, field


def _hex_to_rgb(h: str) -> tuple[int, int, int]:
    s = h.lstrip("#")
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def relative_luminance(hex_color: str) -> float:
    r, g, b = _hex_to_rgb(hex_color)
    def _lin(c: int) -> float:
        v = c / 255.0
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    return 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)


def contrast_ratio(fg_hex: str, bg_hex: str) -> float:
    l1, l2 = relative_luminance(fg_hex), relative_luminance(bg_hex)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


@dataclass(frozen=True)
class AnimalV6Token:
    num: int
    folder: str                  # e.g. "121_red_panda"
    stem: str                    # e.g. "121_Red_Panda_Autumn_Porch"
    short_key: str               # e.g. "121_red_panda"
    slug: str                    # e.g. "animals_121_130/121_red_panda"
    banner_title: str            # 1-2 word minimalist banner title
    banner_sub_vi: str           # concise subtitle (used in Guide/Annual, NOT banner!)
    tracker_tab: str             # visible Excel tab name (<= 24 chars)
    emoji: str
    is_dark: bool
    # Catppuccin-inspired layered tokens
    canvas_tint: str
    card_bg: str
    card_elevated: str
    border_subtle: str
    accent_primary: str
    accent_dark: str
    accent_secondary: str
    accent_soft: str
    text_primary: str
    text_muted: str
    on_accent: str
    # 5-tier GitHub Heatmap ramp (Lv0 empty -> Lv4 max)
    heatmap_5: tuple[str, str, str, str, str]
    # Weekly 5-column palette
    week_head: tuple[str, str, str, str, str]
    week_tint: tuple[str, str, str, str, str]
    # External UI Kit mappings
    fx_mode: str                 # "V6_121" .. "V6_130"
    fx_sprites: tuple[str, str, str, str]  # 4 Fluent UI Emoji PNG keys
    theme_icon: str              # Signature Lucide icon name
    # Rich Vietnamese content
    label_tag: str
    garden_label: str
    grown_label: str
    fx_toast_perfect: str
    fx_toast_demo: str
    habits: tuple[tuple[str, int, float], ...]
    annual_lore: dict = field(default_factory=dict)


ANIMALS_V6: list[AnimalV6Token] = [
    # 121 — Red Panda (Autumn Tea Porch — Warm Latte Terracotta)
    AnimalV6Token(
        num=121, folder="121_red_panda", stem="121_Red_Panda_Autumn_Porch",
        short_key="121_red_panda", slug="animals_121_130/121_red_panda",
        banner_title="RED PANDA", banner_sub_vi="Hiên trà mùa thu ấm áp & lá phong đỏ",
        tracker_tab="🍁 Red Panda", emoji="🍁", is_dark=False,
        canvas_tint="#FDF8F3", card_bg="#FFFFFF", card_elevated="#FFF7ED",
        border_subtle="#EBD5C5", accent_primary="#B8421B", accent_dark="#8C2F12",
        accent_secondary="#D97706", accent_soft="#FDECE2",
        text_primary="#3B2318", text_muted="#6E4C3C", on_accent="#FFFFFF",
        heatmap_5=("#F5ECE6", "#FCD7BE", "#F5A677", "#DF6B3B", "#A33614"),
        week_head=("#B8421B", "#C85A17", "#B45309", "#9A3412", "#A14A20"),
        week_tint=("#FFF5EE", "#FFF7ED", "#FFFBEB", "#FEF3EC", "#FDF4EE"),
        fx_mode="V6_121", fx_sprites=("maple_leaf", "fallen_leaf", "teacup", "sparkles"),
        theme_icon="flame",
        label_tag="AUTUMN TEA PORCH", garden_label="HIÊN TRÀ LÁ PHONG",
        grown_label="🍁 NGÀY ẤM ÁP\n(≥ 75%):",
        fx_toast_perfect="🍁 Hiên trà mùa thu 100%! Gấu trúc đỏ nâng tách trà lá phong chúc mừng bạn!",
        fx_toast_demo="🍁 Maple Drift 60 FPS! Lá phong đỏ & hơi trà ấm đang bay lượn mượt mà!",
        habits=(
            ("Pha tách trà ấm & khởi động sáng 6h30", 28, 0.90),
            ("Tập trung sâu 2 phiên Deep Work không điện thoại", 26, 0.87),
            ("Đi bộ thư giãn 25 phút hít thở khí trời", 25, 0.84),
            ("Đọc sách giấy / học kỹ năng mới 30 phút", 26, 0.86),
            ("Uống đủ 2L nước ấm & ăn bữa lành mạnh", 30, 0.91),
            ("Thu dọn bàn làm việc gọn gàng cuối ngày", 27, 0.88),
            ("Viết 3 điều biết ơn bên hiên trà tối", 26, 0.85),
            ("Tắt màn hình sớm & đi ngủ trước 23h00", 26, 0.84),
        ),
    ),
    # 122 — Sea Otter (Pearl Cove — Coastal Teal & Shell Coral)
    AnimalV6Token(
        num=122, folder="122_sea_otter", stem="122_Sea_Otter_Pearl_Cove",
        short_key="122_sea_otter", slug="animals_121_130/122_sea_otter",
        banner_title="SEA OTTER", banner_sub_vi="Vịnh ngọc trai xanh trong & vỏ sò pastel",
        tracker_tab="🐚 Sea Otter", emoji="🐚", is_dark=False,
        canvas_tint="#F2FAFB", card_bg="#FFFFFF", card_elevated="#ECFEFF",
        border_subtle="#C3E6EB", accent_primary="#0F766E", accent_dark="#115E59",
        accent_secondary="#E11D48", accent_soft="#DFF7F5",
        text_primary="#13383B", text_muted="#3B6266", on_accent="#FFFFFF",
        heatmap_5=("#E8F4F5", "#B5EBE6", "#67D2C8", "#20A89E", "#0F766E"),
        week_head=("#0F766E", "#0E7490", "#0284C7", "#115E59", "#0369A1"),
        week_tint=("#F0FDFA", "#ECFEFF", "#F0F9FF", "#ECFDF5", "#EFF6FF"),
        fx_mode="V6_122", fx_sprites=("bubbles", "spiral_shell", "water_wave", "sparkles"),
        theme_icon="sparkles",
        label_tag="PEARL COVE", garden_label="VỊNH NGỌC TRAI",
        grown_label="🐚 NGÀY NGỌC TRAI\n(≥ 75%):",
        fx_toast_perfect="🐚 Vịnh ngọc trai 100%! Rái cá biển tặng viên ngọc trai lấp lánh mừng bạn!",
        fx_toast_demo="🐚 Pearl Bubble Ascent 60 FPS! Bong bóng ngọc trai & sóng xanh đã kích hoạt!",
        habits=(
            ("Uống 1 ly nước lọc ngay khi vừa thức dậy", 30, 0.92),
            ("Bơi / giãn cơ / vận động nhẹ nhàng 30 phút", 24, 0.83),
            ("Hoàn thành 3 đầu việc quan trọng nhất ngày", 27, 0.89),
            ("Học ngoại ngữ / nghe podcast 20 phút", 25, 0.85),
            ("Chăm sóc da & dưỡng ẩm buổi sáng tối", 29, 0.91),
            ("Ghi chép thu chi & giữ ngân sách tinh gọn", 26, 0.86),
            ("Đọc 15 trang sách thư giãn trước khi ngủ", 25, 0.84),
            ("Ngủ đủ 7.5–8 tiếng giữ năng lượng tươi mới", 27, 0.86),
        ),
    ),
    # 123 — Quokka (Morning Bakery — Golden Croissant & Honey)
    AnimalV6Token(
        num=123, folder="123_quokka", stem="123_Quokka_Morning_Bakery",
        short_key="123_quokka", slug="animals_121_130/123_quokka",
        banner_title="QUOKKA", banner_sub_vi="Tiệm bánh sớm nắng vàng & mật ong thơm lừng",
        tracker_tab="🥐 Quokka", emoji="🥐", is_dark=False,
        canvas_tint="#FEFBF3", card_bg="#FFFFFF", card_elevated="#FFFBEB",
        border_subtle="#EDE0C4", accent_primary="#A16207", accent_dark="#854D0E",
        accent_secondary="#EA580C", accent_soft="#FEF3C7",
        text_primary="#3F2B11", text_muted="#6B512D", on_accent="#FFFFFF",
        heatmap_5=("#F5F0E4", "#FDE68A", "#FBBF24", "#D97706", "#92400E"),
        week_head=("#A16207", "#B45309", "#C2410C", "#92400E", "#A15C13"),
        week_tint=("#FFFBEB", "#FEFCE8", "#FFF7ED", "#FEF9C3", "#FFFDF2"),
        fx_mode="V6_123", fx_sprites=("croissant", "honey_pot", "sunflower", "sparkles"),
        theme_icon="sun",
        label_tag="MORNING BAKERY", garden_label="TIỆM BÁNH SỚM",
        grown_label="🥐 NGÀY NỞ NỤ CƯỜI\n(≥ 75%):",
        fx_toast_perfect="🥐 Tiệm bánh Quokka 100%! Nụ cười rạng rỡ & croissant mật ong dành tặng bạn!",
        fx_toast_demo="🥐 Golden Croissant Pop 60 FPS! Bánh sừng bò & hũ mật ong vàng đã bùng nổ!",
        habits=(
            ("Thức dậy tươi cười & chuẩn bị bữa sáng ngon", 28, 0.90),
            ("Lập danh sách 3 mục tiêu trọng tâm buổi sáng", 27, 0.88),
            ("Làm việc tập trung không lướt mạng xã hội", 26, 0.86),
            ("Vận động 25 phút giữ cơ thể dẻo dai", 24, 0.83),
            ("Uống đủ 2L nước & hạn chế đồ uống nhiều đường", 28, 0.89),
            ("Tự nấu ăn / mang bữa trưa lành mạnh", 25, 0.85),
            ("Gửi lời cảm ơn hoặc mỉm cười với người xung quanh", 29, 0.92),
            ("Nghỉ ngơi thư thái & ngủ trước 23h00", 26, 0.85),
        ),
    ),
    # 124 — Shima Enaga (Winter Forest — Frosty Sky & Berry Red)
    AnimalV6Token(
        num=124, folder="124_shima_enaga", stem="124_Shima_Enaga_Winter_Forest",
        short_key="124_shima_enaga", slug="animals_121_130/124_shima_enaga",
        banner_title="SHIMA ENAGA", banner_sub_vi="Rừng đông tuyết trắng & chim bông tuyết nhỏ",
        tracker_tab="❄️ Shima Enaga", emoji="❄️", is_dark=False,
        canvas_tint="#F4F9FD", card_bg="#FFFFFF", card_elevated="#F0F7FF",
        border_subtle="#CBDDF0", accent_primary="#0369A1", accent_dark="#075985",
        accent_secondary="#E11D48", accent_soft="#E0F2FE",
        text_primary="#17304A", text_muted="#46607A", on_accent="#FFFFFF",
        heatmap_5=("#EBF2F7", "#BAE6FD", "#60B9F5", "#0284C7", "#075985"),
        week_head=("#0369A1", "#1D4ED8", "#0284C7", "#0F766E", "#1E40AF"),
        week_tint=("#F0F9FF", "#EFF6FF", "#F0FDFA", "#F5F9FF", "#EEF6FF"),
        fx_mode="V6_124", fx_sprites=("snowflake", "strawberry", "bird", "sparkles"),
        theme_icon="award",
        label_tag="WINTER FOREST", garden_label="RỪNG ĐÔNG TUYẾT TRẮNG",
        grown_label="❄️ NGÀY TUYẾT RƠI\n(≥ 75%):",
        fx_toast_perfect="❄️ Rừng đông 100%! Ba bé chim Shima Enaga xếp chồng ăn mừng cùng bạn!",
        fx_toast_demo="❄️ Snowflake Waltz 60 FPS! Vũ điệu bông tuyết & dâu rừng đông đã kích hoạt!",
        habits=(
            ("Thức dậy đúng giờ & mở cửa đón gió trong lành", 28, 0.89),
            ("Học chuyên môn / ngoại ngữ tập trung 45 phút", 26, 0.87),
            ("Tập thể dục / yoga làm ấm cơ thể 25 phút", 25, 0.85),
            ("Hoàn tất toàn bộ công việc ưu tiên trước 18h", 26, 0.86),
            ("Uống đủ nước ấm & bổ sung trái cây tươi", 29, 0.91),
            ("Đọc sách tĩnh lặng 20 phút buổi tối", 26, 0.86),
            ("Sắp xếp không gian sống tối giản gọn gàng", 27, 0.88),
            ("Giữ ấm cơ thể & đi ngủ sớm trước 23h00", 27, 0.87),
        ),
    ),
    # 125 — Axolotl (Sakura Pond — Blossom Pink & Soft Rose)
    AnimalV6Token(
        num=125, folder="125_axolotl", stem="125_Axolotl_Sakura_Pond",
        short_key="125_axolotl", slug="animals_121_130/125_axolotl",
        banner_title="AXOLOTL", banner_sub_vi="Hồ hoa anh đào hồng phấn & bong bóng nước",
        tracker_tab="🌸 Axolotl", emoji="🌸", is_dark=False,
        canvas_tint="#FDF6F9", card_bg="#FFFFFF", card_elevated="#FFF1F7",
        border_subtle="#F0CFE0", accent_primary="#BE185D", accent_dark="#9D174D",
        accent_secondary="#EC4899", accent_soft="#FCE7F3",
        text_primary="#43182E", text_muted="#75415C", on_accent="#FFFFFF",
        heatmap_5=("#F7EBF1", "#FBCFE8", "#F472B6", "#DB2777", "#9D174D"),
        week_head=("#BE185D", "#DB2777", "#A21CAF", "#C026D3", "#9D174D"),
        week_tint=("#FDF2F8", "#FCE7F3", "#FAF5FF", "#FFF1F2", "#FDF4FF"),
        fx_mode="V6_125", fx_sprites=("cherry_blossom", "bubbles", "hibiscus", "sparkles"),
        theme_icon="heart",
        label_tag="SAKURA POND", garden_label="HỒ HOA ANH ĐÀO",
        grown_label="🌸 NGÀY ANH ĐÀO\n(≥ 75%):",
        fx_toast_perfect="🌸 Hồ hoa anh đào 100%! Bé Axolotl đội vòng hoa sakura chúc mừng bạn!",
        fx_toast_demo="🌸 Sakura Petal Swirl 60 FPS! Cánh hoa anh đào & bong bóng hồng đang xoay mượt!",
        habits=(
            ("Skincare sáng tối & uống 2L nước lọc dịu nhẹ", 30, 0.92),
            ("Tập pilates / đi bộ nhẹ nhàng 25 phút", 25, 0.85),
            ("Hoàn thành 3 nhiệm vụ quan trọng nhất hôm nay", 27, 0.89),
            ("Học 15 từ vựng hoặc 1 bài học kỹ năng mới", 26, 0.86),
            ("Ăn nhiều rau xanh & trái cây tươi mỗi ngày", 28, 0.88),
            ("Dành 15 phút viết nhật ký cảm xúc & chữa lành", 25, 0.85),
            ("Hạn chế lướt màn hình vô thức quá 30 phút", 24, 0.82),
            ("Ngủ sớm dưỡng nhan trước 23h00", 27, 0.87),
        ),
    ),
    # 126 — Shiba Inu (Matcha Cafe — Cozy Matcha & Warm Caramel)
    AnimalV6Token(
        num=126, folder="126_shiba_inu", stem="126_Shiba_Inu_Matcha_Cafe",
        short_key="126_shiba_inu", slug="animals_121_130/126_shiba_inu",
        banner_title="SHIBA INU", banner_sub_vi="Quán cà phê matcha xanh dịu & bánh ngọt",
        tracker_tab="🍵 Shiba Matcha", emoji="🍵", is_dark=False,
        canvas_tint="#F6FAF3", card_bg="#FFFFFF", card_elevated="#F0F9EB",
        border_subtle="#CCE0C4", accent_primary="#15803D", accent_dark="#166534",
        accent_secondary="#B45309", accent_soft="#DCFCE7",
        text_primary="#1A3321", text_muted="#43634B", on_accent="#FFFFFF",
        heatmap_5=("#ECF3EA", "#BBF7D0", "#4ADE80", "#16A34A", "#166534"),
        week_head=("#15803D", "#047857", "#4D7C0F", "#166534", "#0F766E"),
        week_tint=("#F0FDF4", "#ECFDF5", "#F7FEE7", "#F2FBF4", "#F0FDFA"),
        fx_mode="V6_126", fx_sprites=("teacup", "shortcake", "clover", "sparkles"),
        theme_icon="check-circle-2",
        label_tag="MATCHA CAFE", garden_label="TIỆM CÀ PHÊ MATCHA",
        grown_label="🍵 NGÀY AN NHIÊN\n(≥ 75%):",
        fx_toast_perfect="🍵 Quán Matcha 100%! Barista Shiba Inu mời bạn ly matcha latte thơm lừng!",
        fx_toast_demo="🍵 Matcha Whisk Spiral 60 FPS! Tách matcha, bánh ngọt & cỏ 4 lá đã kích hoạt!",
        habits=(
            ("Pha tách trà matcha & lên kế hoạch ngày mới", 28, 0.90),
            ("2 phiên học tập / làm việc sâu không gián đoạn", 27, 0.88),
            ("Chạy bộ hoặc dạo công viên 30 phút", 25, 0.84),
            ("Đọc sách chuyên ngành hoặc tiểu thuyết 25 phút", 26, 0.86),
            ("Uống đủ nước & giảm caffeine sau 15h chiều", 29, 0.91),
            ("Ghi chép tài chính cá nhân gọn gàng mỗi tối", 26, 0.87),
            ("Dọn góc bàn học sạch sẽ sẵn sàng cho sáng mai", 28, 0.89),
            ("Đặt điện thoại ra xa & ngủ trước 23h00", 26, 0.85),
        ),
    ),
    # 127 — Fennec Fox (Starry Oasis — DARK COZY MODE inspired by Catppuccin Mocha!)
    AnimalV6Token(
        num=127, folder="127_fennec_fox", stem="127_Fennec_Fox_Starry_Oasis",
        short_key="127_fennec_fox", slug="animals_121_130/127_fennec_fox",
        banner_title="FENNEC FOX", banner_sub_vi="Ốc đảo đêm sao tím thẫm & ánh trăng vàng (Dark Cozy)",
        tracker_tab="🌙 Fennec Night", emoji="🌙", is_dark=True,
        canvas_tint="#141428", card_bg="#1E1E38", card_elevated="#28284A",
        border_subtle="#434372", accent_primary="#9333EA", accent_dark="#7E22CE",
        accent_secondary="#FACC15", accent_soft="#312456",
        text_primary="#F5F3FF", text_muted="#C4B5FD", on_accent="#FFFFFF",
        heatmap_5=("#252545", "#433075", "#6D3FB8", "#9F5DF5", "#FACC15"),
        week_head=("#7E22CE", "#4338CA", "#6D28D9", "#5B21B6", "#3730A3"),
        week_tint=("#241F45", "#1F2248", "#271F4A", "#221C42", "#1C2044"),
        fx_mode="V6_127", fx_sprites=("crescent_moon", "shooting_star", "glowing_star", "sparkles"),
        theme_icon="moon",
        label_tag="STARRY OASIS • DARK COZY", garden_label="ỐC ĐẢO ĐÊM SAO",
        grown_label="🌙 ĐÊM SAO SÁNG\n(≥ 75%):",
        fx_toast_perfect="🌙 Ốc đảo đêm sao 100%! Cáo Fennec gọi mưa sao băng rực sáng chúc mừng bạn!",
        fx_toast_demo="🌙 Desert Meteor Shower 60 FPS! Sao băng vàng & trăng lưỡi liềm trên Dark Cozy!",
        habits=(
            ("Định hình 3 mục tiêu ưu tiên đầu ngày rõ ràng", 28, 0.90),
            ("Deep Focus 60 phút trong không gian yên tĩnh", 27, 0.88),
            ("Học lập trình / ngoại ngữ / nghiên cứu 30 phút", 26, 0.87),
            ("Uống đủ 2L nước & vận động giãn cơ 20 phút", 28, 0.89),
            ("Đọc sách dưới ánh đèn vàng dịu 25 phút", 26, 0.86),
            ("Viết nhật ký phản tư ngắn cuối ngày", 25, 0.85),
            ("Tắt thông báo & giảm ánh sáng xanh sau 22h", 26, 0.86),
            ("Ngủ sâu chất lượng đủ 7.5–8 tiếng mỗi đêm", 27, 0.87),
        ),
    ),
    # 128 — Harp Seal (Aurora Ice — Arctic Cyan & Aurora Violet)
    AnimalV6Token(
        num=128, folder="128_harp_seal", stem="128_Harp_Seal_Aurora_Ice",
        short_key="128_harp_seal", slug="animals_121_130/128_harp_seal",
        banner_title="HARP SEAL", banner_sub_vi="Cực quang Bắc Cực rực rỡ & hải cẩu bông trắng",
        tracker_tab="💎 Harp Seal", emoji="💎", is_dark=False,
        canvas_tint="#F3FAFC", card_bg="#FFFFFF", card_elevated="#ECF9FD",
        border_subtle="#C1E4EE", accent_primary="#0E7490", accent_dark="#155E75",
        accent_secondary="#7C3AED", accent_soft="#DCF6FC",
        text_primary="#14323D", text_muted="#3F606D", on_accent="#FFFFFF",
        heatmap_5=("#E8F4F7", "#A5F3FC", "#38BDF8", "#0284C7", "#6D28D9"),
        week_head=("#0E7490", "#0284C7", "#6D28D9", "#0F766E", "#1D4ED8"),
        week_tint=("#ECFEFF", "#F0F9FF", "#F5F3FF", "#F0FDFA", "#EFF6FF"),
        fx_mode="V6_128", fx_sprites=("snowflake", "gem_stone", "comet", "sparkles"),
        theme_icon="zap",
        label_tag="AURORA ICE", garden_label="VỊNH CỰC QUANG",
        grown_label="💎 NGÀY CỰC QUANG\n(≥ 75%):",
        fx_toast_perfect="💎 Cực quang 100%! Bé hải cẩu bông vỗ tay rực sáng dải cực quang chúc mừng!",
        fx_toast_demo="💎 Aurora Curtain Ribbon 60 FPS! Dải tinh thể cực quang & tuyết đã kích hoạt!",
        habits=(
            ("Thức dậy sảng khoái & uống ly nước mát buổi sáng", 29, 0.91),
            ("Tập thể dục / cardio 30 phút tăng sức bền", 25, 0.84),
            ("Hoàn thành khối công việc quan trọng nhất sáng", 27, 0.89),
            ("Tránh trì hoãn: quy tắc 5 phút bắt tay vào việc", 26, 0.86),
            ("Học 1 kỹ năng mới hoặc luyện ngoại ngữ 25 phút", 26, 0.87),
            ("Ăn uống thanh đạm, đủ đạm & chất xơ", 28, 0.88),
            ("Thiền / hít thở sâu 10 phút xả căng thẳng", 25, 0.85),
            ("Ngủ sớm tái tạo năng lượng trước 23h00", 27, 0.87),
        ),
    ),
    # 129 — Lop Bunny (Strawberry Picnic — Crimson Berry & Meadow Green)
    AnimalV6Token(
        num=129, folder="129_lop_bunny", stem="129_Lop_Bunny_Strawberry_Picnic",
        short_key="129_lop_bunny", slug="animals_121_130/129_lop_bunny",
        banner_title="LOP BUNNY", banner_sub_vi="Picnic dâu tây chín mọng trên thảm cỏ xanh",
        tracker_tab="🍓 Lop Bunny", emoji="🍓", is_dark=False,
        canvas_tint="#FAFDF7", card_bg="#FFFFFF", card_elevated="#FFF5F7",
        border_subtle="#EBD0D7", accent_primary="#BE123C", accent_dark="#9F1239",
        accent_secondary="#15803D", accent_soft="#FFE4E9",
        text_primary="#3D1521", text_muted="#6E3B4A", on_accent="#FFFFFF",
        heatmap_5=("#F6ECEF", "#FECDD3", "#FB7185", "#E11D48", "#9F1239"),
        week_head=("#BE123C", "#E11D48", "#15803D", "#C2410C", "#9F1239"),
        week_tint=("#FFF1F2", "#FFE4E6", "#F0FDF4", "#FFF7ED", "#FDF2F8"),
        fx_mode="V6_129", fx_sprites=("strawberry", "ribbon", "sparkling_heart", "blossom"),
        theme_icon="heart",
        label_tag="STRAWBERRY PICNIC", garden_label="ĐỒNG CỎ DÂU TÂY",
        grown_label="🍓 NGÀY NGỌT NGÀO\n(≥ 75%):",
        fx_toast_perfect="🍓 Picnic dâu tây 100%! Thỏ tai cụp đội vòng dâu ngọt ngào chúc mừng bạn!",
        fx_toast_demo="🍓 Berry Hop & Ribbon Burst 60 FPS! Dâu tây, nơ hồng & tim đang nhảy tung tăng!",
        habits=(
            ("Ăn sáng đầy đủ dinh dưỡng & trái cây tươi", 29, 0.91),
            ("Đi bộ ngoài trời hoặc nhảy dây 25 phút", 25, 0.85),
            ("Chinh phục 3 việc ưu tiên lớn nhất trong ngày", 27, 0.89),
            ("Đọc sách / viết lách sáng tạo 25 phút", 26, 0.86),
            ("Uống đủ 2L nước lọc, hạn chế nước ngọt", 29, 0.90),
            ("Dọn dẹp phòng ốc thơm tho gọn gàng", 27, 0.88),
            ("Chăm sóc bản thân & thư giãn không áp lực", 28, 0.90),
            ("Lên giường trước 22h45 & ngủ thật ngon", 26, 0.86),
        ),
    ),
    # 130 — Koala (Eucalyptus Clouds — Dreamy Lavender Rainbow Finale #130!)
    AnimalV6Token(
        num=130, folder="130_koala", stem="130_Koala_Eucalyptus_Clouds",
        short_key="130_koala", slug="animals_121_130/130_koala",
        banner_title="KOALA", banner_sub_vi="Mây bạch đàn cầu vồng — Siêu phẩm chốt mốc #130",
        tracker_tab="☁️ Koala 130", emoji="☁️", is_dark=False,
        canvas_tint="#FAF8FE", card_bg="#FFFFFF", card_elevated="#F5F1FE",
        border_subtle="#DDD1F5", accent_primary="#6D28D9", accent_dark="#5B21B6",
        accent_secondary="#0284C7", accent_soft="#EDE9FE",
        text_primary="#261844", text_muted="#56437A", on_accent="#FFFFFF",
        heatmap_5=("#F0ECF7", "#DDD6FE", "#A78BFA", "#7C3AED", "#5B21B6"),
        week_head=("#6D28D9", "#0284C7", "#DB2777", "#0D9488", "#D97706"),
        week_tint=("#F5F3FF", "#F0F9FF", "#FDF2F8", "#F0FDFA", "#FFFBEB"),
        fx_mode="V6_130", fx_sprites=("cloud", "rainbow", "party_popper", "glowing_star"),
        theme_icon="trophy",
        label_tag="EUCALYPTUS CLOUDS • #130", garden_label="XỨ MÂY BẠCH ĐÀN",
        grown_label="☁️ NGÀY CẦU VỒNG\n(≥ 75%):",
        fx_toast_perfect="🌈 XỨ MÂY BẠCH ĐÀN 100% (MỐC #130)! Koala vương miện cầu vồng chúc mừng bạn!",
        fx_toast_demo="🌈 Rainbow Cloud Celebration 60 FPS (#130)! Mây hồng, cầu vồng & pháo giấy đã nổ!",
        habits=(
            ("Thức dậy nhẹ nhàng 6h30 & duỗi người thư thái", 28, 0.91),
            ("Hoàn thành 3 ưu tiên chiến lược quan trọng nhất", 28, 0.90),
            ("Học hỏi điều mới & đọc sách 30 phút mỗi ngày", 27, 0.88),
            ("Vận động đều đặn 25 phút giữ nhịp năng lượng", 26, 0.86),
            ("Uống đủ 2L nước & ăn uống cân bằng thanh sạch", 30, 0.92),
            ("Kiểm soát tài chính & nuôi dưỡng mục tiêu dài hạn", 27, 0.88),
            ("Viết 3 dòng biết ơn & tổng kết ngày dịu êm", 28, 0.89),
            ("Ngủ sớm dưỡng sức trước 23h00 mỗi đêm", 27, 0.88),
        ),
    ),
]


def verify_all_wcag_contrast() -> list[dict]:
    """Verify WCAG AA (>= 4.5:1) contrast across all 10 v6.0 themes (especially Dark Cozy #127!)."""
    report = []
    for tk in ANIMALS_V6:
        checks = {
            "text_on_card": contrast_ratio(tk.text_primary, tk.card_bg),
            "text_on_elev": contrast_ratio(tk.text_primary, tk.card_elevated),
            "text_on_soft": contrast_ratio(tk.text_primary, tk.accent_soft),
            "muted_on_card": contrast_ratio(tk.text_muted, tk.card_bg),
            "on_accent": contrast_ratio(tk.on_accent, tk.accent_primary),
        }
        min_c = min(checks.values())
        assert min_c >= 4.5, f"WCAG contrast < 4.5 on #{tk.num} {tk.banner_title}: {checks}"
        report.append({"num": tk.num, "title": tk.banner_title, "dark": tk.is_dark, "min_ratio": round(min_c, 2), **checks})
    return report


if __name__ == "__main__":
    rep = verify_all_wcag_contrast()
    print("=== WCAG AA CONTRAST AUDIT (ALL >= 4.5:1 REQUIRED) ===")
    for r in rep:
        mode = "DARK " if r["dark"] else "LIGHT"
        print(
            f"  ✓ #{r['num']} {r['title']:12s} [{mode}] | text/card={r['text_on_card']:.2f} "
            f"muted/card={r['muted_on_card']:.2f} on_accent={r['on_accent']:.2f} | min={r['min_ratio']:.2f}:1 PASS"
        )
