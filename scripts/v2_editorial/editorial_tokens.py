"""
editorial_tokens.py — 4-Layer Harmonious Editorial Pastel Design System for Version 2 (#121-#130).

Every template uses a refined 4-layer palette on a crisp pure-white (#FFFFFF) canvas:
  1. Primary Soft Pastel (primary + tint)
  2. Harmonious Secondary Analogous Pastel (secondary + secondary_tint) + Soft Linear Gradient
  3. Warm Butter-Cream Accent (warm_fill + warm_border + warm_ink) for daily note highlights
  4. Deep High-Contrast Ink (ink + muted slate) paired with Georgia (Serif) & Segoe UI typography
"""
from __future__ import annotations

from dataclasses import dataclass


def _hex_rgb(h: str) -> tuple[int, int, int]:
    s = h.lstrip("#")
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def blend_hex(a: str, b: str, t: float) -> str:
    ra, ga, ba = _hex_rgb(a)
    rb, gb, bb = _hex_rgb(b)
    return "#{:02X}{:02X}{:02X}".format(
        int(round(ra * (1.0 - t) + rb * t)),
        int(round(ga * (1.0 - t) + gb * t)),
        int(round(ba * (1.0 - t) + bb * t)),
    )


def relative_luminance(h: str) -> float:
    r, g, b = _hex_rgb(h)
    def _l(v: int) -> float:
        x = v / 255.0
        return x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4
    return 0.2126 * _l(r) + 0.7152 * _l(g) + 0.0722 * _l(b)


def contrast_ratio(fg: str, bg: str) -> float:
    l1, l2 = relative_luminance(fg), relative_luminance(bg)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


@dataclass(frozen=True)
class EditorialAnimal:
    num: int
    folder: str                 # assets/editorial_animals_121_130/<folder>
    stem: str                   # e.g. 121_RedPanda_Autumn_Tea
    en_title: str               # e.g. Red Panda
    en_sub: str                 # e.g. Autumn Tea
    vi_menu_name: str           # Natural Vietnamese menu label for download.ps1/sh
    vi_tagline: str             # Quiet editorial subtitle
    # 4-Layer Harmonious Pastel Palette + 2-Layer Anti-Glare Stationery Paper
    canvas: str                 # Outer paper canvas (~91-93% lightness, e.g. #E9F0F6)
    paper: str                  # Inner soft ivory/pastel card & grid paper (~97% lightness, e.g. #F8FAFC)
    primary: str                # Primary pastel mid-tone (e.g. #7BAFD4 Ice Blue)
    tint: str                   # Primary soft card fill (e.g. #E6F2FA)
    secondary: str              # Analogous pastel partner (e.g. #A79ED6 Mist Lavender)
    secondary_tint: str         # Secondary soft card fill (e.g. #EAE6F8)
    ink: str                    # Deep editorial ink (e.g. #1E2D3D Deep Slate Navy)
    warm_fill: str = "#FDF6DC"  # Warm butter-cream highlight strip
    warm_border: str = "#E8D59C"
    warm_ink: str = "#5B4B24"
    # 8 calm Vietnamese editorial habits (name, goal_days, demo_prob)
    habits: tuple[tuple[str, int, float], ...] = ()
    # 6 gentle S0..S5 companion whispers (NO loud hype or emoji spam!)
    whispers: tuple[str, str, str, str, str, str] = ("", "", "", "", "", "")

    @property
    def tint_soft(self) -> str:
        """Ultra-delicate alternate row tint blended cleanly with soft inner paper."""
        return blend_hex(self.tint, self.paper, 0.56)

    @property
    def border(self) -> str:
        """Crisp 1px editorial hairline tuned for clear separation on soft tinted paper."""
        return blend_hex(self.primary, self.paper, 0.44)

    @property
    def secondary_border(self) -> str:
        """Crisp 1px secondary hairline tuned for soft tinted paper."""
        return blend_hex(self.secondary, self.paper, 0.40)

    @property
    def muted(self) -> str:
        """Refined editorial slate-gray secondary text (#64748B blended softly toward ink)."""
        return blend_hex("#64748B", self.ink, 0.12)

    @property
    def primary_dark(self) -> str:
        """Deep refined primary accent for active pills & WCAG AA numerals."""
        return blend_hex(self.primary, self.ink, 0.54)

    @property
    def secondary_dark(self) -> str:
        """Deep refined secondary accent for harmonious contrast."""
        return blend_hex(self.secondary, self.ink, 0.54)

    @property
    def soft_ink(self) -> str:
        """Gently softened Deep Ink for long-session editorial reading (still > 8.5:1 WCAG AAA on paper)."""
        return blend_hex(self.ink, self.paper, 0.14)

    @property
    def hdr_band_pri(self) -> str:
        """Airy pastel primary header band (replaces harsh dark saturated bars)."""
        return blend_hex(self.primary, self.paper, 0.54)

    @property
    def hdr_band_sec(self) -> str:
        """Airy pastel secondary header band."""
        return blend_hex(self.secondary, self.paper, 0.54)

    @property
    def nav_soft_start(self) -> str:
        """Soft airy pastel left stop for Top Navigation Bar (pairs with soft_ink Regular text)."""
        return blend_hex(self.primary, self.paper, 0.44)

    @property
    def nav_soft_end(self) -> str:
        """Soft airy pastel right stop for Top Navigation Bar."""
        return blend_hex(self.secondary, self.paper, 0.44)

    @property
    def btn_accent(self) -> str:
        """Calm dusty-pastel active pill accent (softer than harsh dark grad_start, crisp with white Regular text)."""
        return blend_hex(self.primary, self.ink, 0.16)

    @property
    def grad_start(self) -> str:
        """Left stop of sleek Top Navigation & Header linear gradient."""
        return blend_hex(self.primary, self.ink, 0.28)

    @property
    def grad_end(self) -> str:
        """Right stop of sleek Top Navigation & Header linear gradient."""
        return blend_hex(self.secondary, self.ink, 0.24)

    @property
    def checked_fill(self) -> str:
        """Soft primary pastel fill on ticked cells (odd weeks)."""
        return blend_hex(self.primary, "#FFFFFF", 0.72)

    @property
    def checked_fill_alt(self) -> str:
        """Soft secondary pastel fill on ticked cells (even weeks)."""
        return blend_hex(self.secondary, "#FFFFFF", 0.72)

    @property
    def week_headers(self) -> tuple[str, str, str, str, str]:
        """5 alternating airy pastel week headers (Primary <-> Secondary, paired with soft_ink Regular)."""
        a_hdr = blend_hex(self.primary, self.paper, 0.48)
        b_hdr = blend_hex(self.secondary, self.paper, 0.48)
        return (a_hdr, b_hdr, a_hdr, b_hdr, a_hdr)

    @property
    def week_tints(self) -> tuple[str, str, str, str, str]:
        """5 alternating ultra-soft pastel weekday strip tints."""
        return (self.tint, self.secondary_tint, self.tint, self.secondary_tint, self.tint)

    @property
    def heatmap_5(self) -> tuple[str, str, str, str, str]:
        """5 harmonious stops transitioning smoothly from soft tint -> primary -> deep secondary-ink."""
        return (
            blend_hex(self.tint, "#FFFFFF", 0.35),       # Lv0: 0%
            blend_hex(self.primary, "#FFFFFF", 0.68),    # Lv1: 1-34%
            blend_hex(self.primary, self.secondary, 0.35),# Lv2: 35-64%
            blend_hex(self.secondary, self.ink, 0.22),   # Lv3: 65-89%
            blend_hex(self.primary, self.ink, 0.48),     # Lv4: 90-100%
        )


EDITORIAL_ANIMALS: list[EditorialAnimal] = [
    EditorialAnimal(
        num=121, folder="121_red_panda", stem="121_RedPanda_Autumn_Tea",
        en_title="Red Panda", en_sub="Autumn Tea",
        vi_menu_name="Bé Gấu Trúc Đỏ - Trà Thu (Tông cam đất kem sữa)",
        vi_tagline="Nhịp sống chậm rãi bên tách trà thu ấm và từng thói quen nhỏ mỗi ngày.",
        canvas="#F2EAE2", paper="#FCF9F6", primary="#C87D55", tint="#F3E3D5", secondary="#D9A78B", secondary_tint="#F5E8DE", ink="#3D2820", warm_fill="#FDF5DC", warm_border="#E4CE92", warm_ink="#5A4520",
        habits=(
            ("Pha tách trà ấm & khởi động sáng nhẹ nhàng", 26, 0.88),
            ("Tập trung sâu 2 phiên Focus không điện thoại", 26, 0.84),
            ("Đi bộ thư giãn 25 phút ngoài trời", 24, 0.78),
            ("Đọc sách giấy hoặc học kỹ năng 30 phút", 26, 0.82),
            ("Uống đủ 2 lít nước và ăn bữa lành mạnh", 28, 0.86),
            ("Thu dọn bàn làm việc gọn gàng cuối ngày", 24, 0.76),
            ("Viết 3 dòng ghi nhận điều tốt đẹp hôm nay", 22, 0.74),
            ("Tắt màn hình sớm và đi ngủ trước 23h00", 24, 0.80),
        ),
        whispers=(
            "Ngày mới tĩnh lặng — bắt đầu từ một việc nhỏ nhất nhé.",
            "Tách trà đầu ngày đã ấm, nhịp tập trung đang vào guồng.",
            "Từng bước thong thả mà đều đặn, bạn đang làm rất tốt.",
            "Hơn nửa chặng đường đã xong, giữ nhịp nhẹ nhàng này nhé.",
            "Chỉ còn một chút nữa thôi để khép lại ngày thật trọn vẹn.",
            "Một ngày thật tròn đầy và bình yên bên hiên trà thu.",
        ),
    ),
    EditorialAnimal(
        num=122, folder="122_sea_otter", stem="122_SeaOtter_Misty_Cove",
        en_title="Sea Otter", en_sub="Misty Cove",
        vi_menu_name="Bé Rái Cá Biển - Vịnh Sương (Tông xanh dương khói & tím nhạt)",
        vi_tagline="Lắng dịu tâm trí như mặt vịnh sớm, kiên trì từng vòng tập trung.",
        canvas="#E9F0F6", paper="#F8FAFC", primary="#7BAFD4", tint="#E1EEF8", secondary="#A79ED6", secondary_tint="#E6E2F6", ink="#1E2D3D", warm_fill="#FDF6DC", warm_border="#E4CE92", warm_ink="#5B4B24",
        habits=(
            ("Uống một cốc nước ấm ngay sau khi thức dậy", 28, 0.88),
            ("Hoàn thành 2 phiên Focus 25 phút đầu ngày", 26, 0.84),
            ("Giãn cơ cổ vai gáy 15 phút giữa buổi", 24, 0.78),
            ("Đọc tài liệu chuyên môn hoặc sách 25 phút", 25, 0.80),
            ("Ghi chép thu chi và kiểm tra ngân sách ngày", 24, 0.76),
            ("Đi dạo hít thở sâu không mang tai nghe", 22, 0.74),
            ("Chăm sóc da và thư giãn trước khi ngủ", 26, 0.84),
            ("Ngủ đủ giấc và giữ giờ nghỉ ổn định", 26, 0.82),
        ),
        whispers=(
            "Mặt vịnh còn yên ả — chọn một việc nhẹ nhàng để mở đầu.",
            "Vỏ sò khẽ hé sáng, nhịp kỷ luật hôm nay đã bắt đầu.",
            "Bình tĩnh trôi theo dòng chảy công việc, không vội vàng.",
            "Đã vượt qua nửa ngày với sự tập trung rất đáng tự hào.",
            "Gần chạm viên ngọc tròn đầy rồi, hoàn thiện nốt nhé.",
            "Trọn vẹn 100% — mặt biển phẳng lặng cho buổi tối thật êm.",
        ),
    ),
    EditorialAnimal(
        num=123, folder="123_quokka", stem="123_Quokka_Butter_Bakery",
        en_title="Quokka", en_sub="Butter Bakery",
        vi_menu_name="Bé Quokka - Tiệm Bánh Bơ (Tông vàng bơ kem ấm)",
        vi_tagline="Mỗi thói quen hoàn thành là một mẻ bánh ấm thơm vừa ra lò.",
        canvas="#F3ECE0", paper="#FCF9F2", primary="#D4A359", tint="#F6EAD4", secondary="#DFAF9A", secondary_tint="#F5E6DF", ink="#42311E", warm_fill="#EEF5E8", warm_border="#C0D8B1", warm_ink="#334B2B",
        habits=(
            ("Ăn sáng đủ chất trước khi bắt đầu công việc", 28, 0.88),
            ("Chốt 3 ưu tiên chính của ngày trong 5 phút", 26, 0.84),
            ("Tập trung trọn vẹn 2 phiên đồng hồ Focus", 26, 0.82),
            ("Tự chuẩn bị bữa trưa hoặc chọn đồ ăn lành mạnh", 24, 0.78),
            ("Học ngoại ngữ hoặc đọc sách 20 phút", 25, 0.80),
            ("Vận động nhẹ 25 phút giữ năng lượng tích cực", 22, 0.74),
            ("Dọn góc bếp và bàn học ngăn nắp mỗi tối", 24, 0.78),
            ("Nghỉ ngơi đúng giờ để sáng mai thức dậy khỏe", 26, 0.82),
        ),
        whispers=(
            "Hộp quà ngày mới đang chờ bạn mở nắp đầu tiên.",
            "Một chút hương bơ ấm — khởi đầu nhỏ luôn đáng quý.",
            "Nhịp làm việc vui vẻ và gọn gàng đang dần hiện rõ.",
            "Nửa chặng đường đã thơm mùi thành quả rồi đấy.",
            "Chỉ còn vài chi tiết nhỏ nữa là mẻ bánh hoàn hảo.",
            "Hoàn hảo 100% — tự thưởng cho mình phút nghỉ thật ấm nhé.",
        ),
    ),
    EditorialAnimal(
        num=124, folder="124_shima_enaga", stem="124_ShimaEnaga_Winter_Frost",
        en_title="Shima Enaga", en_sub="Winter Frost",
        vi_menu_name="Bé Chim Tuyết Shima - Sương Đông (Tông xanh tuyết & hồng phấn)",
        vi_tagline="Tối giản, trong trẻo và tập trung như buổi sớm mùa đông tinh khôi.",
        canvas="#E9EFF4", paper="#F8FAFC", primary="#7C9EB2", tint="#E1ECF2", secondary="#D49AA8", secondary_tint="#F4E6EC", ink="#243440", warm_fill="#FDF6E2", warm_border="#E5D39E", warm_ink="#594A25",
        habits=(
            ("Mở cửa đón ánh sáng tự nhiên 10 phút sáng", 26, 0.86),
            ("Làm việc sâu 50 phút cho đầu việc quan trọng nhất", 26, 0.82),
            ("Uống đủ nước ấm và hạn chế đồ uống nhiều đường", 28, 0.88),
            ("Sắp xếp hộp thư và danh sách việc gọn gàng", 24, 0.78),
            ("Đọc 15 trang sách trong không gian yên tĩnh", 25, 0.80),
            ("Tập yoga hoặc giãn cơ nhẹ 20 phút", 22, 0.74),
            ("Hạn chế mạng xã hội sau 21h30", 24, 0.76),
            ("Ngủ sớm giữ nhịp sinh học ổn định", 26, 0.82),
        ),
        whispers=(
            "Sương sớm tinh khôi — bắt đầu nhẹ nhàng không áp lực.",
            "Chú chim tuyết nhỏ đã tỉnh giấc cùng bước tick đầu tiên.",
            "Không gian làm việc yên tĩnh giúp từng việc trôi rất êm.",
            "Giữ sự trong trẻo này, bạn đã đi hơn nửa chặng đường.",
            "Gần hoàn tất rồi — cẩn thận chốt nốt phần việc cuối nhé.",
            "Trọn vẹn 100% — gọn gàng, bình thản và đầy kỷ luật.",
        ),
    ),
    EditorialAnimal(
        num=125, folder="125_axolotl", stem="125_Axolotl_Sakura_Mist",
        en_title="Axolotl", en_sub="Sakura Mist",
        vi_menu_name="Bé Kỳ Nhông Axolotl - Hoa Anh Đào (Tông hồng phấn sữa)",
        vi_tagline="Dịu dàng với bản thân mỗi ngày, nuôi dưỡng sự kiên trì bền bỉ.",
        canvas="#F4E9EE", paper="#FCF8FA", primary="#D88CA3", tint="#F8E4EC", secondary="#ABA1D8", secondary_tint="#EAE6F7", ink="#452630", warm_fill="#FDF6E0", warm_border="#E4D19B", warm_ink="#5B4A24",
        habits=(
            ("Chăm sóc da buổi sáng và uống cốc nước lọc", 28, 0.88),
            ("Hoàn thành 2 phiên Focus tập trung không gián đoạn", 26, 0.84),
            ("Bổ sung rau xanh và trái cây trong bữa ăn", 26, 0.82),
            ("Vận động nhẹ hoặc đi bộ 25 phút buổi chiều", 24, 0.78),
            ("Dành 25 phút học điều mới hoặc đọc sách", 25, 0.80),
            ("Dọn gọn góc cá nhân trong 10 phút mỗi tối", 24, 0.76),
            ("Viết nhật ký cảm xúc ngắn trước khi ngủ", 22, 0.74),
            ("Thư giãn mắt và đi ngủ trước 23h00", 26, 0.82),
        ),
        whispers=(
            "Bong bóng hoa đào khẽ chờ nét đánh dấu đầu tiên của bạn.",
            "Khởi động thật dịu dàng — cứ tiến từng bước nhỏ thôi.",
            "Nhịp sống nhẹ nhàng mà đều đặn đang nở hoa từng chút.",
            "Hơn nửa mục tiêu hôm nay đã xong, thật đáng khen.",
            "Chỉ còn chút xíu nữa là trọn vòng hoa đào hôm nay.",
            "100% trọn vẹn — một ngày dịu êm và trọn nghĩa yêu bản thân.",
        ),
    ),
    EditorialAnimal(
        num=126, folder="126_shiba_inu", stem="126_ShibaInu_Matcha_Studio",
        en_title="Shiba Inu", en_sub="Matcha Studio",
        vi_menu_name="Bé Cún Shiba - Phòng Trà Matcha (Tông xanh trà sữa dịu)",
        vi_tagline="Tĩnh tại trong phòng trà xanh, tập trung sâu và hoàn thành trọn việc.",
        canvas="#EAEFE7", paper="#F9FBF8", primary="#7A9B76", tint="#E3EFE0", secondary="#CFAF82", secondary_tint="#F4EBD9", ink="#263624", warm_fill="#FDF6DE", warm_border="#E2D199", warm_ink="#574922",
        habits=(
            ("Thức dậy đúng giờ và dọn giường gọn gàng", 28, 0.88),
            ("Hoàn thành phiên Deep Work 50 phút buổi sáng", 26, 0.84),
            ("Pha trà hoặc uống đủ 2 lít nước trong ngày", 28, 0.86),
            ("Học chuyên môn hoặc thực hành kỹ năng 30 phút", 25, 0.80),
            ("Đi bộ hoặc tập thể dục 30 phút cho tinh thần sáng", 24, 0.78),
            ("Ghi lại 1 bài học hoặc ý tưởng hay trong ngày", 22, 0.74),
            ("Tắt thông báo công việc sau 20h00", 24, 0.76),
            ("Đọc vài trang sách và ngủ đủ 7.5 tiếng", 26, 0.82),
        ),
        whispers=(
            "Tách matcha vừa pha xong — sẵn sàng cho ngày tập trung.",
            "Khởi đầu vững vàng, từng thói quen đang vào đúng nhịp.",
            "Sự điềm tĩnh tạo nên hiệu suất bền vững nhất.",
            "Hơn nửa ngày đã gọn ghẽ, tiếp tục giữ mạch tập trung nhé.",
            "Gần hoàn thành cả bảng rồi, chốt nốt thật êm nào.",
            "100% hoàn hảo — phòng trà matcha ghi nhận một ngày xuất sắc.",
        ),
    ),
    EditorialAnimal(
        num=127, folder="127_fennec_fox", stem="127_FennecFox_Starry_Indigo",
        en_title="Fennec Fox", en_sub="Starry Lavender",
        vi_tagline="Tĩnh lặng dưới ánh sao tím dịu, giữ tâm trí sáng rõ từng giờ.",
        vi_menu_name="Bé Cáo Fennec - Đêm Sao Tím (Tông tím oải hương sáng dịu)",
        canvas="#ECECF6", paper="#F9F9FC", primary="#7F84B8", tint="#E5E6F7", secondary="#B89AD4", secondary_tint="#EFE7F8", ink="#25284A", warm_fill="#FDF6DC", warm_border="#E4CE92", warm_ink="#5B4B24",
        habits=(
            ("Xác định 3 đầu việc quan trọng nhất đầu ngày", 26, 0.86),
            ("Tập trung sâu 2 phiên đồng hồ không xao nhãng", 26, 0.84),
            ("Học ngoại ngữ hoặc nghiên cứu tài liệu 30 phút", 25, 0.80),
            ("Uống đủ nước và giãn cơ nhẹ 15 phút", 26, 0.82),
            ("Rà soát tiến độ tuần và sắp xếp lịch ngày mai", 24, 0.78),
            ("Đọc sách dưới ánh đèn ấm 20 phút buổi tối", 24, 0.78),
            ("Giảm ánh sáng xanh trước giờ đi ngủ 45 phút", 22, 0.74),
            ("Ngủ sâu đủ giấc để nạp lại năng lượng", 26, 0.82),
        ),
        whispers=(
            "Vầng trăng chàm thanh bình — bắt đầu từ mục tiêu đầu tiên.",
            "Chú cáo nhỏ đã mở mắt đồng hành cùng nhịp học hôm nay.",
            "Sự tập trung yên tĩnh đang đưa bạn tiến rất chắc chắn.",
            "Vượt qua nửa chặng với độ tập trung đáng ngưỡng mộ.",
            "Sắp chạm ánh sao trọn vẹn rồi, hoàn thiện bước cuối nhé.",
            "100% trọn vẹn — một ngày tĩnh lặng mà thật rực rỡ.",
        ),
    ),
    EditorialAnimal(
        num=128, folder="128_harp_seal", stem="128_HarpSeal_Glacial_Mint",
        en_title="Harp Seal", en_sub="Glacial Mint",
        vi_menu_name="Bé Hải Cẩu Bông - Băng Bạc Hà (Tông xanh bạc hà mát lành)",
        vi_tagline="Mát lành, thanh thoát và đều đặn cho cả sức khỏe lẫn công việc.",
        canvas="#E7F1EF", paper="#F7FBFA", primary="#68A8A0", tint="#DFF0ED", secondary="#9CB4DF", secondary_tint="#E5ECFA", ink="#1D3B37", warm_fill="#FCF6E0", warm_border="#E1D19B", warm_ink="#584A24",
        habits=(
            ("Uống nước lọc và hít thở sâu 5 phút buổi sáng", 28, 0.88),
            ("Hoàn thành 2 phiên Focus liền mạch 25 phút", 26, 0.84),
            ("Vận động 25 phút hoặc bơi/đi bộ nhanh", 24, 0.78),
            ("Ăn bữa cân bằng, giảm đồ chiên rán và ngọt", 26, 0.80),
            ("Đọc sách hoặc nghe podcast kiến thức 20 phút", 24, 0.78),
            ("Kiểm tra danh sách việc và dọn không gian làm việc", 24, 0.76),
            ("Ghi lại 1 điều khiến bạn cảm thấy biết ơn", 22, 0.74),
            ("Đi ngủ đúng giờ và giữ phòng ngủ thoáng mát", 26, 0.82),
        ),
        whispers=(
            "Tinh thể bạc hà trong veo — mời bạn bắt đầu nhịp mới.",
            "Bước khởi động thật êm, giữ tâm thế nhẹ nhõm nhé.",
            "Đều đặn từng chút một là bí quyết đi đường dài.",
            "Đã đi qua hơn nửa bảng hôm nay một cách thật mượt mà.",
            "Sắp về đích rồi — hoàn thành nốt để nghỉ ngơi trọn vẹn.",
            "100% hoàn hảo — cảm giác thanh thoát của một ngày kỷ luật.",
        ),
    ),
    EditorialAnimal(
        num=129, folder="129_lop_bunny", stem="129_LopBunny_Berry_Cream",
        en_title="Lop Bunny", en_sub="Berry Cream",
        vi_menu_name="Bé Thỏ Tai Cụp - Kem Dâu (Tông hồng dâu & xanh lá dịu)",
        vi_tagline="Ngọt ngào vừa đủ, chăm chút từng thói quen nhỏ như giỏ dâu mới hái.",
        canvas="#F4E9EB", paper="#FCF8F9", primary="#CF7480", tint="#F7E3E7", secondary="#8FB58E", secondary_tint="#E5F0E5", ink="#472027", warm_fill="#FDF6E0", warm_border="#E4D29B", warm_ink="#5A4A24",
        habits=(
            ("Thức dậy nhẹ nhàng và chuẩn bị bữa sáng lành mạnh", 28, 0.88),
            ("Hoàn thành 2 phiên Focus không lướt điện thoại", 26, 0.84),
            ("Bổ sung trái cây tươi và uống đủ nước lọc", 26, 0.82),
            ("Dành 30 phút cho việc học hoặc dự án cá nhân", 25, 0.80),
            ("Đi dạo hoặc vận động nhẹ 20 phút buổi chiều", 24, 0.78),
            ("Chăm sóc không gian sống sạch đẹp 10 phút", 24, 0.76),
            ("Ghi chép lại kế hoạch ngắn gọn cho ngày mai", 22, 0.74),
            ("Chăm sóc bản thân và đi ngủ trước 23h00", 26, 0.82),
        ),
        whispers=(
            "Chiếc giỏ mây nhỏ đang chờ những trái dâu đầu tiên.",
            "Khởi đầu thật dễ thương — từng tick nhỏ đều có ý nghĩa.",
            "Giỏ thành quả hôm nay đang đầy dần lên rồi nhé.",
            "Hơn nửa ngày đã xong xuôi, giữ nhịp ấm áp này nào.",
            "Chỉ còn chút nữa là đầy ắp giỏ dâu hôm nay rồi.",
            "100% trọn vẹn — buổi tối thảnh thơi dành riêng cho bạn.",
        ),
    ),
    EditorialAnimal(
        num=130, folder="130_koala", stem="130_Koala_Eucalyptus_Cloud",
        en_title="Koala", en_sub="Eucalyptus Cloud",
        vi_menu_name="Bé Gấu Koala - Mây Bạch Đàn (Tông xanh xám bạch đàn & tím dịu)",
        vi_tagline="Thư thái giữa tầng mây bạch đàn, kỷ luật bền vững không kiệt sức.",
        canvas="#E9EEEC", paper="#F8FAF9", primary="#849B91", tint="#E2ECE8", secondary="#B5A6D4", secondary_tint="#ECE8F7", ink="#27352F", warm_fill="#FBF5DE", warm_border="#E1D099", warm_ink="#574924",
        habits=(
            ("Khởi đầu chậm rãi không cầm điện thoại 20 phút đầu", 26, 0.86),
            ("Hoàn thành 2 phiên Focus sâu 25–50 phút", 26, 0.84),
            ("Uống đủ nước và nghỉ mắt định kỳ mỗi giờ", 28, 0.88),
            ("Đọc sách hoặc trau dồi kỹ năng 25 phút", 25, 0.80),
            ("Vận động giãn cơ 20 phút giải tỏa căng thẳng", 24, 0.78),
            ("Kiểm tra tài chính và thu gọn đầu việc tồn đọng", 24, 0.76),
            ("Viết 3 dòng suy ngẫm nhẹ nhàng cuối ngày", 22, 0.74),
            ("Ngủ sớm đủ 7.5–8 tiếng giữ năng lượng bền lâu", 26, 0.82),
        ),
        whispers=(
            "Đám mây bạch đàn êm ái — bắt đầu nhịp ngày thật khoan thai.",
            "Tỉnh giấc nhẹ nhàng, một bước nhỏ đã khởi động cả ngày.",
            "Nhịp làm việc cân bằng giúp bạn đi xa mà không mệt.",
            "Hơn nửa hành trình hôm nay đã hoàn tất thật chỉn chu.",
            "Còn một chút cuối cùng để khép ngày thật đẹp nhé.",
            "100% hoàn hảo — nghỉ ngơi thật sâu giữa tầng mây yên bình.",
        ),
    ),
]


def verify_editorial_contrast() -> list[dict]:
    report = []
    for a in EDITORIAL_ANIMALS:
        r_ink_w = contrast_ratio(a.ink, "#FFFFFF")
        r_ink_t = contrast_ratio(a.ink, a.tint)
        r_pri_dk = contrast_ratio(a.primary_dark, a.tint)
        assert r_ink_w >= 7.0, f"{a.stem}: ink/white contrast too low ({r_ink_w:.2f})"
        assert r_ink_t >= 6.5, f"{a.stem}: ink/tint contrast too low ({r_ink_t:.2f})"
        assert r_pri_dk >= 4.2, f"{a.stem}: primary_dark/tint contrast too low ({r_pri_dk:.2f})"
        report.append({"num": a.num, "stem": a.stem, "ink_tint": round(r_ink_t, 2), "pri_dk": round(r_pri_dk, 2)})
    return report
