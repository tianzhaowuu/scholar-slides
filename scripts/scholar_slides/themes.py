"""配色、字体、字号。所有页型只从这里取值，换主题只改这一处。"""

THEMES = {
    # navy 学院蓝 / forest 墨绿 / mono 黑白。主色用于标题和深色页；强调色只给「要观众盯住的那一处」用，一页最多一两处
    "navy": dict(primary="1F3A5F", accent="A6262B", text="1F2328", muted="5B6472",
                tint="EEF2F7", accent_tint="FBEEE9", line="C9D1DC",
                dark_text="FFFFFF", dark_muted="B8C6D9",
                chart=["1F3A5F", "A6262B", "6F8FAF", "8A8F98", "2E7D6B"], vivid="E0322E"),
    "forest": dict(primary="1E4D3B", accent="9C3B23", text="1F2320", muted="5C6660",
               tint="EDF3EF", accent_tint="FAEEEA", line="C7D3CC",
               dark_text="FFFFFF", dark_muted="B6CBBF",
               chart=["1E4D3B", "B5452B", "6E9483", "B3BCB7", "3B6EA5"], vivid="D9381E"),
    "mono": dict(primary="1A1A1A", accent="C0392B", text="1A1A1A", muted="5F5F5F",
               tint="F2F2F2", accent_tint="FBECEA", line="CCCCCC",
               dark_text="FFFFFF", dark_muted="BDBDBD",
               chart=["1A1A1A", "C0392B", "7F7F7F", "BFBFBF", "2C6FAD"], vivid="E02020"),
}

# 苹果风（style="apple"）：白底或黑底、浅灰卡片、苹果蓝强调色。参考 apple-bento-grid 的设计令牌
THEMES["apple"] = dict(primary="1D1D1F", accent="0071E3", text="1D1D1F", muted="6E6E73",
                       tint="F5F5F7", accent_tint="E8F1FC", line="D2D2D7",
                       dark_text="F5F5F7", dark_muted="A1A1A6", section_bg="000000", accent_on_dark="2997FF",
                       style="apple", chart=["0071E3", "FF9F0A", "34C759", "8E8E93", "AF52DE"],
                       # 重点内容用的鲜艳色（!!…!!）：苹果系统红，和冷色调的章节色相区分得开
                       vivid="FF3B30",
                       # 四个相邻的冷色相（蓝、青绿、靛蓝、紫），每章一个：(文字用深色, 亮色, 极浅底色)。
                       # 第四个原来是天蓝 0077C8，和第一章的蓝几乎分不开（2026-11-28 审图发现），改成紫
                       art=[("0071E3", "5AC8FA", "EAF3FE"), ("00879E", "30C1D6", "E3F6F8"),
                            ("5856D6", "8E8CF0", "EFEFFD"), ("8944AB", "C38BE8", "F5EEFB")],
                       # 标题底带（每章一个，比 art 里的浅底色稍深）和带色相的卡片底色（比底带更浅）
                       band=["DDEBFC", "D6F0F4", "E5E4FB", "EEE3F8"],
                       card_tint=["F1F6FE", "EEF8FA", "F4F3FE", "F8F4FC"])
THEMES["apple-dark"] = dict(primary="F5F5F7", accent="2997FF", text="F5F5F7", muted="A1A1A6",
                            tint="1C1C1E", accent_tint="0A2540", line="3A3A3C",
                            dark_text="F5F5F7", dark_muted="A1A1A6", bg="000000", section_bg="000000",
                            accent_on_dark="2997FF",
                            style="apple", chart=["2997FF", "FF9F0A", "30D158", "8E8E93", "BF5AF2"], vivid="FF453A",
                            art=[("2997FF", "5AC8FA", "0B2340"), ("2FC5DD", "64D2FF", "07282D"),
                                 ("8E8CF0", "B4B2FF", "1C1B3D"), ("BF5AF2", "DA8FFF", "2A1636")],
                            band=["0E2A4D", "0A3036", "211F4A", "2A1838"],
                            card_tint=["141C26", "121F21", "19182A", "1E1726"])

# 学术汇报（组会、会议、答辩）的默认主题：白底，整套一个主色（结论条、表头、强调）+ 一个重点红，
# 不按章换色、不放装饰。配合 Deck(frame=...) 套用单位或课题组模板的标题栏和 logo。
THEMES["academic"] = dict(primary="1F2328", accent="3E7C7B", text="1F2328", muted="5B6472",
                          tint="F2F5F5", accent_tint="E3EFEE", line="C9D1D3",
                          dark_text="FFFFFF", dark_muted="D2D2D7", section_bg="1F2328",
                          style="frame", vivid="C81018",
                          # 图表系列色里不放红色：红色留给 highlight 标出的那个点
                          chart=["3E7C7B", "9AA5AD", "4A6FA5", "D9A441", "7B5EA7"])

THEME_ALIAS = {"学院蓝": "navy", "墨绿": "forest", "黑白": "mono", "苹果": "apple", "苹果深色": "apple-dark",
               "学术": "academic", "组会": "academic"}

FONTS = {
    # latin = 西文字体，ea = 中文字体。都是 Windows 和 Mac 版 Office 自带的，WPS 也有。
    # 英文为主的稿子里中文字体只在出现汉字时起作用。
    # sub_latin / sub_ea：解释性副标题（封面、章节页、结尾页的副标题，目录说明，内容页的引导句）用的
    # 圆润字体，西文排斜体：Calibri 的笔画末端是圆的；中文用等线，不排斜体（中文斜体是机器硬拉的，难看）。
    "classic": dict(latin="Arial", ea="微软雅黑", title_latin="Cambria", title_ea="微软雅黑",
                    sub_latin="Calibri", sub_ea="等线"),
    # 苹果风：SF Pro 在 Windows/WPS 上没有，用同属 Helvetica 一路的 Arial，标题收紧字距
    "apple":   dict(latin="Arial", ea="微软雅黑", title_latin="Arial", title_ea="微软雅黑",
                    sub_latin="Calibri", sub_ea="等线"),
    "sans":    dict(latin="Arial", ea="微软雅黑", title_latin="Arial", title_ea="微软雅黑",
                    sub_latin="Calibri", sub_ea="等线"),
    "calibri": dict(latin="Calibri", ea="微软雅黑", title_latin="Calibri", title_ea="微软雅黑",
                    sub_latin="Calibri", sub_ea="等线"),
    "serif":   dict(latin="Times New Roman", ea="宋体", title_latin="Arial", title_ea="微软雅黑",
                    sub_latin="Calibri", sub_ea="等线"),
}

# 引擎自动写到页面上的文字
LABELS = {
    "en": dict(agenda="Outline", where="where", note="Note", example="Example", answer="Answer",
               figure="Figure {n}. ", source="Source: ", conclusions="Conclusions",
               references="References", sep="  |  ", dot="  ·  ", gap="\u2003", credits="Image credits"),
    "zh": dict(agenda="目录", where="其中", note="注意", example="例题", answer="答",
               figure="图 {n}　", source="来源：", conclusions="结论",
               references="参考文献", sep="　｜　", dot="　·　", gap="\u3000", credits="图片来源"),
}

# 字号（磅）。talk = 讲给人听（投影、现场讲），read = 发给人看（课件讲义、自学）
SIZES = {
    "talk": dict(title=30, body=22, sub=19, small=16, caption=13, source=11, footer=10,
                 formula=26, cover=40, section=36, min_body=16),
    "read": dict(title=28, body=18, sub=16, small=14, caption=12, source=10, footer=10,
                 formula=22, cover=38, section=34, min_body=13),
    # 组会、答辩这类信息量大的研究汇报：老师要看数字，每页放「证据 + 解读 + 结论条」
    "dense": dict(title=22, body=16, sub=15, small=13, caption=11, source=10, footer=10,
                  formula=20, cover=36, section=30, min_body=11),
}

# 每页正文字数上限，按「词」计：1 个英文单词 = 1，2 个汉字 = 1。标题、来源、讲稿不算。
# talk 约 40 词（学术演讲的常见上限），read 约 100 词
WORD_BUDGET = {"talk": 45, "read": 100, "dense": 260}
