"""中文样例（read 模式、墨绿主题、宋体正文）：检验中文排版和前一个样例没用到的页型。"""
import os
import sys

SKILL = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
sys.path.insert(0, os.path.join(SKILL, "scripts"))
from scholar_slides import Deck  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "power-flow"))       # 示意图和英文样例共用一个画图脚本
import figures  # noqa: E402

THREE_BUS = figures.three_bus(os.path.join(HERE, "figures", "three-bus.png"), theme="forest", lang="zh")
d = Deck("变压器等效电路", short="变压器", lang="zh", theme="forest", mode="read", font="serif")
d.cover("变压器等效电路", subtitle="从理想变压器到 T 形等效电路", author="主讲人",
        affiliation="电气工程学院", event="电力系统导论 第 4 讲", date="2026 年 11 月")
d.bullets("学完本讲，你应该能做到这四件事",
          ["说出理想变压器的三个假设，以及它们各自忽略了什么",
           ("画出 T 形等效电路，并解释每个元件的物理意义", ["励磁支路：铁心损耗和励磁电流", "串联支路：绕组电阻和漏抗"]),
           "用开路、短路试验数据算出等效电路参数",
           "把二次侧参数折算到一次侧"],
          note={"label": "易错点", "text": "折算时阻抗乘以变比的**平方**，电压和电流只乘或除以变比本身。"})
d.statement("等效电路用电阻和电抗模拟磁场里的能量流动",
            ["电阻对应损耗，电抗对应储存在磁场里的能量"])
d.formula("理想变压器的电压比等于匝数比",
          [r"\frac{U_1}{U_2}=\frac{N_1}{N_2}=k", r"Z_2'=k^2 Z_2\quad\text{（折算到一次侧）}"],
          where=[("k", "变比"), (r"Z_2'", "折算到一次侧的二次侧阻抗")])
d.figure("三节点系统里，变压器支路也用同样的方法建模", THREE_BUS,
         caption="示意图", source="自绘", layout="full")
d.table("开路试验测励磁支路，短路试验测串联支路",
        ["试验", "接线", "测得", "求出"],
        [["开路试验", "低压侧加额定电压，高压侧开路", "$P_0$、$I_0$", "$R_m$、$X_m$"],
         ["短路试验", "高压侧加低电压，低压侧短路", "$P_k$、$U_k$", "$R_k$、$X_k$"]])
d.summary(["理想变压器：电压比等于匝数比", "T 形电路：励磁支路加串联支路", "参数由开路、短路试验求出"])
d.save(os.path.join(HERE, "zh-demo.pptx"))
