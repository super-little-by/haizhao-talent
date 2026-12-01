# -*- coding: utf-8 -*-
"""把报名表和简历姓名导入人才库。英文信息译成中文，姓名按简历原文保留。"""
import os
import re
import sqlite3
from datetime import datetime

import openpyxl
from werkzeug.security import generate_password_hash

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "talent.db")
EXCEL_PATH = r"C:\Users\DELL\Desktop\全部简历\2026年海招简历汇总表（医药类）.xlsx"
RESUME_DIR = r"C:\Users\DELL\Desktop\全部简历"
RESUME_EXTS = (".pdf", ".doc", ".docx", ".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp")
REF_YEAR, REF_MONTH = 2026, 11

DROP = {"龚嘉丽", "黄小", "David", "Dingye Li", "连祎雯"}

# 改名后的简历文件 -> 报名表里的原姓名来源文件
RENAMES = [
    ("姚悦临.pdf", "Yuelin Yao.pdf"),
    ("孟海景.pdf", "Haijing Meng.pdf"),
    ("张功宇.pdf", "Gongyu Zhang.pdf"),
    ("张晓璐.pdf", "Xiaolu Zhang.pdf"),
    ("李秀楠.pdf", "Xiunan Yuki Li.pdf"),
    ("杨宇晴.pdf", "Yuqing Yang.pdf"),
    ("林燕.pdf", "Yan Lin.pdf"),
    ("楚冰心.pdf", "Bingxin Chu.pdf"),
    ("武涵睿.pdf", "Hanrui Wu.pdf"),
    ("王纪新.pdf", "Jixin Wang.pdf"),
    ("门靖轩.pdf", "Jingxuan Men.pdf"),
    ("陈懿雯.pdf", "Yiwen Chen.pdf"),
    ("顾轶洋.pdf", "Yiyang Gu.pdf"),
    ("王允玥.docx", "Yunyue Wang.docx"),
    ("陈靖谕cv.docx", "Jingyu Chen.docx"),
    ("谢尧臣.doc", "Yaochen Xie.doc"),
    ("cv_Andrew Zhou.pdf", "Xingyu Zhou.pdf"),
    ("CV_洪佳音.pdf", "Jiayin Hong.pdf"),
    ("Hou Wenjie.pdf", "Wenjie Hou.pdf"),
    ("XijinChen.CV.pdf", "Xijin Chen.pdf"),
    ("CV of Xiaolu Wang.pdf", "Xiaolu Wang.pdf"),
    ("CV-Rumeng Wang_Cam.pdf", "Rumeng Wang.pdf"),
    ("CV_Ruoyu_Miao.pdf", "Ruoyu Miao.pdf"),
    ("CV_Wen Wang.pdf", "Wen Wang.pdf"),
    ("CV_ZHONGYI Liang.pdf", "Zhongyi (Zachary) Liang.pdf"),
    ("Rui Yang academic CV.pdf", "Rui Yang.pdf"),
    ("吴怡婷(1).png", "Yiting Wu (1).png"),
    ("吴怡婷(2).png", "Yiting Wu (2).png"),
    ("11-蒋艳.pdf", "Yan Jiang.pdf"),
    ("14-马如龙.pdf", "Rulong Ma.pdf"),
    ("17-王俊凯.pdf", "JunKai Wang.pdf"),
    ("19-杨雨寒.pdf", "Yuhan Yang.pdf"),
    ("21-郭栋山.pdf", "Dongshan Guo.pdf"),
    ("24-王逸哲.pdf", "Yizhe Wang.pdf"),
    ("25-何肇华.pdf", "Zhaohua He.pdf"),
    ("27-罗同俊.pdf", "Tongjun Luo.pdf"),
    ("29-郑焱.pdf", "Yan Zheng.pdf"),
    ("3-管仲阳.pdf", "Zhongyang Guan.pdf"),
    ("31-刘润恺.pdf", "Runkai Liu.pdf"),
    ("32-郭都.pdf", "Du Guo.pdf"),
    ("33-李佳.pdf", "Li Jia.pdf"),
    ("34-盛欣毅.pdf", "Xinyi Sheng.pdf"),
    ("4-房雨晴.pdf", "Yuqing Fang.pdf"),
    ("40-杨迅尧.pdf", "Xunyao Yang.pdf"),
    ("41-刘加伟.pdf", "Jiawei Liu.pdf"),
    ("43-熊锦绮.pdf", "Jinqi Xiong.pdf"),
    ("47-秦毓辰(1).pdf", "Yuchen Qin.pdf"),
    ("48-张晏铭.pdf", "Zhang Yan-Ming.pdf"),
    ("49-陈涛.pdf", "Tao Chen.pdf"),
    ("5-刘少杰.pdf", "Liu Shaojie.pdf"),
    ("55-周雨涛.pdf", "Zhou Yutao.pdf"),
    ("56-刘宇钦.pdf", "Yuqin Liu.pdf"),
    ("6-马辰凯.pdf", "Chenkai Ma.pdf"),
    ("7-魏祥涛.pdf", "Xiangtao Wei.pdf"),
    ("8-焦煜桐.pdf", "Yutong Jiao.pdf"),
    ("9-边霁.pdf", "Ji (Peter) Bian.pdf"),
    ("2-鲁皓辰.png", "Haochen Lu.png"),
    ("26-冯谙.png", "Felix (An) Feng.png"),
    ("30-侯君华.png", "Junhua Hou.png"),
    ("54-张婧帆.png", "Jingfan Zhang.png"),
    ("37-张珈铭.jpg", "Jiaming Zhang.jpg"),
    ("16-贾经纬.docx", "Jingwei Jia.docx"),
    ("18-苏菲.docx", "Su Fei.docx"),
    ("22-桑晨.docx", "Chen Sang.docx"),
    ("53-陈彦.doc", "Yan Chen.doc"),
    ("20-QING XU.doc", "Qing Xu.doc"),
    ("12-Yaoti Cheng.pdf", "Yaoti Cheng.pdf"),
    ("36-xuanrui  zhang .pdf", "Xuanrui Zhang.pdf"),
    ("38-Kuiye Ding.pdf", "Kuiye Ding.pdf"),
    ("42-Huihui Yu.pdf", "Huihui Yu.pdf"),
    ("10-zhi-cheng xiao.docx", "Zhi-Cheng Xiao.docx"),
    ("[10]有cv-新加坡站-吴嘉言-高分子材料用于免疫治疗和诊断-南洋理工大学博士后.pdf", "Wu Jiayan.pdf"),
    ("[12]有cv-新加坡站-张鑫智-生物医学工程-新加坡国立大学.pdf", "Zhang Xinzhi.pdf"),
    ("[13]有cv-新加坡站-袁征超-生物材料软硬组织再生-nus研究员.pdf", "Zhengchao Yuan.pdf"),
    ("[14]有cv-新加坡站-苗宏-生物医学材料-西南大学副教授.pdf", "Hong Miao.pdf"),
    ("[15]有cv-新加坡站-Wufan JIA-健康传播-南洋理工大学副研究员.pdf", "Wufan Jia.pdf"),
    ("[17]有cv-新加坡站-ZHOU SIYUAN-化工-北京理工大学.pdf", "Zhou Siyuan.pdf"),
    ("[18]有cv-新加坡站-WU CHENSHU-电子信息-南洋理工大学.pdf", "Wu Chenshu.pdf"),
    ("[1]有cv-新加坡站-熊云-质谱分析化学-美国MUSC高级研究科学家.pdf", "Yun Xiong.pdf"),
    ("[20]有cv-新加坡站-李东豪-化学生物学-南洋理工大学博士后.pdf", "Donghao Li.pdf"),
    ("[21]有cv-新加坡站-Asim Shakeel-AI驱动的能源优化-浙江大学博士后研究员.pdf", "Asim Shakeel.pdf"),
    ("[22]有cv-新加坡站-XU JIAQI-医疗大数据-北京理工大学.pdf", "Xu Jiaqi.pdf"),
    ("[25]有cv-新加坡站-Xia Hongping- 肿瘤学与药理学-新加坡国立大学Visiting Scholars.pdf", "Hongping Xia.pdf"),
    ("[26]有cv-新加坡站-王蒙-生物医学工程-新加坡国立大学研究员.pdf", "Meng Wang.pdf"),
    ("[2]有cv-新加坡站-郭俊松-核酸化学生物学-新加坡国立大学博士后.pdf", "Guo Junsong.pdf"),
    ("[34]有cv-新加坡站-郑洋-DNA修饰及催化-新加坡国立大学博士后.pdf", "Yang Zheng.pdf"),
    ("[35]有cv-新加坡站-嵇成龙-有机合成-新加坡国立大学博士后.pdf", "Chenglong Ji.pdf"),
    ("[37]有cv-新加坡站-汪冠豪-基础医学-新加坡国立大学博后.pdf", "Guanhao Wang.pdf"),
    ("[38]有cv-新加坡站-徐仕硕-有机化学-新加坡国立大学博士后.pdf", "Shi-Shuo Xu.pdf"),
    ("[3]有cv-新加坡站-谢大通-化学工程-新加坡国立大学.pdf", "Datong Xie.pdf"),
    ("[43]有cv-新加坡站-周乔-电子健康-哈尔滨工业大学.pdf", "Zhou Qiao.pdf"),
    ("[44]有cv-新加坡站会-WEI WENBIN-AI人工智能-NUS & NTU.pdf", "魏文彬.pdf"),
    ("[7]有cv-新加坡站-杨翥成-原子精确纳米材料-新加坡国立大学博士后.pdf", "Zhucheng Yang.pdf"),
    ("【11】宋子鹏-首尔国立大学-博士-城市生态与防灾.pdf.pdf", "Song Zipeng.pdf"),
    ("【12】李诗颖-首尔国立大学-博士-中西医结合治疗肿瘤.pdf.pdf", "Shiying Li.pdf"),
    ("【14】ZHANG KAIXUAN-中国科学技术大学-博士-Condensed matter physics.pdf.pdf", "Kai-Xuan Zhang.pdf"),
    ("【15】陈婧妍-成均馆大学-博士-药学（药物分析）.pdf.pdf", "Chen Jingyan.pdf"),
    ("【18】张煜-香港大学-博士-结构生物学.pdf.pdf", "Yu Zhang.pdf"),
    ("【19】杨婷婷-南京大学-博士-结构生物学.pdf.pdf", "Tingting Yang.pdf"),
    ("【21】冯培皓-香港大学-博士-矫形与创伤外科.pdf.pdf", "Peihao Feng.pdf"),
    ("【25】林志军-首尔国立大学-博士-融合科学院 分子医学及生物制药.pdf.pdf", "Zhijun Lin.pdf"),
    ("【26】王庆-香港理工大学-博士-人工智能、健康信息监测与处理、传感器.pdf.pdf", "Qing Wang.pdf"),
    ("【32】刘思怡-首尔国立大学-博士-微生物学.pdf.pdf", "Liu Siyi.pdf"),
    ("【34】张亦君-首尔国立大学-博士-化学.pdf.pdf", "Yijun Zhang.pdf"),
    ("【37】王思雨-汉阳大学-博士-公司金融.pdf", "Siyu Wang.pdf"),
    ("【38】谢依颖-首尔国立大学-博士-电子催化.pdf.pdf", "Cheah Yi Ying.pdf"),
    ("【39】颜鑫-首尔国立大学-博士-植物免疫.pdf.pdf", "Xin Yan.pdf"),
    ("【40】龙婷玉-首尔国立大学-博士-材料.pdf.pdf", "Tingyu Long.pdf"),
    ("【43】Wang YuTong-首尔国立大学-博士-细胞表面RNA图谱的绘制及功能研究.pdf.pdf", "Yutong Wang.pdf"),
    ("【45】朴正玉-梨花女子大学-博士-生物医用材料与药物递送.pdf.pdf", "Piao Zhengyu.pdf"),
    ("【46】吴方溶-首尔大学-博士-肿瘤.pdf.pdf", "Wu Fangrong.pdf"),
    ("【48】朴银花-首尔国立大学-博士-计算机科学 新药开发.pdf.pdf", "Yinhua Piao.pdf"),
    ("【49】邓昭文-首尔国立大学-博士-城市规划.pdf.pdf", "Zhaowen Deng.pdf"),
    ("【50】仝天-首尔国立大学-博士-临床医学 食品营养学.pdf.pdf", "Tian Tong.pdf"),
    ("【51】毛晓雪-首尔国立大学-博士-教育学.pdf", "Xiaoxue Mao.pdf"),
    ("【52】李大川-首尔国立大学-博士-管理学 信息管理系统 人机交互.pdf", "Li Dachuan.pdf"),
    ("【56】王晨昱-首尔国立大学-博士-Game Design.pdf.pdf", "Wang Chenyu.pdf"),
    ("【58】宾泓源-首尔国立大学-博士-材料科学与工程.pdf.pdf", "Hongyuan Bin.pdf"),
    ("【5】陈钦杪-哈尔滨工业大学-博士-光学.pdf.pdf", "Qinmiao Chen.pdf"),
    ("【60】赵燕飞-兰州大学-博士-物理学.pdf.pdf", "Yanfei Zhao.pdf"),
    ("【63】王静晗-首尔国立大学-博士-材料科学与工程.pdf.pdf", "Jinghan Wang.pdf"),
    ("【65】郑润教-首尔国立大学-博士-药学（天然药物化学）.pdf.pdf", "Runjiao Zheng.pdf"),
    ("【66】黄卫华-首尔大学-博士-机器人.pdf.pdf", "Weihua Peter Huang.pdf"),
    ("【6】黄麟茜-首尔国立大学-博士-以 Foodservice·Marketing 为研究基础，结合营养流行病学、膳.pdf.pdf", "Huang Linxi.pdf"),
    ("【71】赵华政-香港中文大学-博士-Biomedical Sciences.pdf.pdf", "Huazheng Zhao.pdf"),
    ("【73】安晨-香港大学-博士-OLED.pdf.pdf", "Chen An.pdf"),
    ("【74】陈兆峰-香港大学-博士-机械工程.pdf.pdf", "Chen Zhaofeng.pdf"),
    ("【76】ZHANG RUONAN-香港大学-博士-口腔医学.pdf.pdf", "Ruonan Zhang.pdf"),
    ("【82】仓一涵-东南大学-博士-无线通信.pdf.pdf", "Yihan Cang.pdf"),
    ("【83】王溅卉-香港大学-博士-流感病毒进化.pdf.pdf", "Jianhui Wang.pdf"),
    ("【85】周志劼-香港科技大学-博士-不对称催化，有机电化学.pdf.pdf", "Zhijie Zhou.pdf"),
    ("【86】杨洁-香港大学-博士-化学.pdf.pdf", "Yang Jie.pdf"),
    ("【87】陈坤-香港大学-博士-抗肿瘤药物的研究.pdf.pdf", "Kun Chen.pdf"),
    ("【89】杨昶-香港大学-博士-纳米药物递送.pdf.pdf", "Chang Yang.pdf"),
    ("【91】薛坤仑-香港理工大学-博士-消费者行为学.pdf", "Kunlun Xue.pdf"),
    ("【93】胡千行-香港大学-博士-内分泌 氨基酸以及2型糖尿病.pdf.pdf", "Qianxing Hu.pdf"),
    ("【96】甘雨洁-香港大学-博士-肝癌, RNA biology.pdf.pdf", "Yujie Gan.pdf"),
    ("【9】韩文静-汉阳大学-博士-全渠道零售与渠道竞争，零售门店生存与退出，新设门店经营绩效预测，商圈与空间分析.pdf", "Han Wenjing.pdf"),
]

DIRECTIONS = {
    "AI safety": "人工智能安全",
    "AI 歌词自动生成": "人工智能歌词自动生成",
    "AI4FS (AI for Food Health & Safety)": "面向食品健康与安全的人工智能",
    "AI人工智能、机器人、电子计算机": "人工智能、机器人与电子计算机",
    "AI医学影像处理（眼科）以及AI手术机器人（眼科以及神经肿瘤学）": "人工智能医学影像处理（眼科），以及人工智能手术机器人（眼科及神经肿瘤学）",
    "AI医疗": "人工智能医疗",
    "AI驱动的能源优化、预测建模、模型预测控制、模仿学习、智能环境系统": "人工智能驱动的能源优化、预测建模、模型预测控制、模仿学习与智能环境系统",
    "Biomedical Sciences": "生物医学",
    "CAR-T cell therapy & Nano CAR-T in AML": "嵌合抗原受体T细胞治疗，以及纳米嵌合抗原受体T细胞治疗急性髓系白血病",
    "Chemistry (Organic Synthesis, Asymmetric Catalysis, Synthesis of Biologically active molecules and Organic Functional Materials etc)": "化学（有机合成、不对称催化、生物活性分子合成与有机功能材料等）",
    "Computational Biology, Molecular Simulation, AIDD, Protein Design,  Biophysics.": "计算生物学、分子模拟、人工智能药物设计、蛋白质设计、生物物理学",
    "Condensed matter physics": "凝聚态物理",
    "DNA修饰及催化": "脱氧核糖核酸修饰及催化",
    "Game Design": "游戏设计",
    "Genetics; cancer biology": "遗传学；肿瘤生物学",
    "MOF材料以及空气污染物的治理": "金属有机框架材料及空气污染物治理",
    "Neuroscience and drug development": "神经科学与药物研发",
    "OLED": "有机发光二极管",
    "Oncology and Pharmacology": "肿瘤学与药理学",
    "Pharmacy": "药学",
    "Read-Across预测，计算毒理，NAMs新方法学，ASO核酸药物": "交叉解读预测、计算毒理学、新方法学，以及反义寡核苷酸核酸药物",
    "Wastewater treatment": "污水处理",
    "ai安全": "人工智能安全",
    "civil": "土木工程",
    "fuel cell": "燃料电池",
    "transport biology and venom peptide drug discovery": "转运生物学与毒液多肽药物发现",
    "以 Foodservice·Marketing 为研究基础，结合营养流行病学、膳": "以餐饮服务与市场营销为研究基础，结合营养流行病学与膳食研究",
    "分子生物学 - circRNA的合成以及翻译机制探索": "分子生物学：环状核糖核酸的合成及翻译机制",
    "化学工程 - 电催化CO2还原": "化学工程：电催化二氧化碳还原",
    "实体瘤CAR-T细胞治疗、患者来源肿瘤模型与转化研究，以及肠道炎症免疫调控机制。": "实体瘤嵌合抗原受体T细胞治疗、患者来源肿瘤模型与转化研究，以及肠道炎症的免疫调控机制",
    "电催化CO2RR，电解水": "电催化二氧化碳还原，电解水",
    "细胞表面RNA图谱的绘制及功能研究": "细胞表面核糖核酸图谱的绘制及功能研究",
    "肝癌, RNA biology": "肝癌与核糖核酸生物学",
    "计算机视觉，自然语言处理，数据挖掘，智能体Agent": "计算机视觉、自然语言处理、数据挖掘与智能体",
    "边缘AI, 无线通信": "边缘人工智能与无线通信",
}

ORG_REPLACEMENTS = [
    ("University College London", "伦敦大学学院"),
    ("University of Cambridge", "剑桥大学"),
    ("University of Technology Sydney", "悉尼科技大学"),
    ("University of Wollongong", "卧龙岗大学"),
    ("University of Birmingham", "伯明翰大学"),
    ("University of Bristol", "布里斯托大学"),
    ("University of Sussex", "萨塞克斯大学"),
    ("University of Sydney", "悉尼大学"),
    ("Wellcome Sanger Institute", "威康桑格研究所"),
    ("Curtin University", "科廷大学"),
    ("Monash University", "莫纳什大学"),
    ("Monash university", "莫纳什大学"),
    ("Postdoctrate fellow at SJTU", "上海交通大学博士后"),
    ("Visiting Scholars", "访问学者"),
    ("Research fellow", "研究员"),
    ("Research Fellow", "研究员"),
    ("Researcher", "研究员"),
    ("sydney uni", "悉尼大学"),
    ("University of sydney", "悉尼大学"),
    ("NUS & NTU", "新加坡国立大学与南洋理工大学"),
    ("NTU联培", "南洋理工大学联合培养"),
    ("CSIRO", "澳大利亚联邦科学与工业研究组织"),
    ("MUSC", "南卡罗来纳医科大学"),
    ("UNSW", "新南威尔士大学"),
    ("unsw", "新南威尔士大学"),
    ("NUS", "新加坡国立大学"),
    ("NTU", "南洋理工大学"),
    ("UTS", "悉尼科技大学"),
    ("Usyd", "悉尼大学"),
    ("usyd", "悉尼大学"),
    ("PhD", "博士"),
    ("Agrifor", "阿格里弗公司"),
]

JOURNALS = [
    ("Angewandte Chemie International Edition", "德国应用化学"),
    ("Angew. Chem. Int. Ed.", "德国应用化学"),
    ("Nature Nanotechnology", "自然·纳米技术"),
    ("Nature Communications", "自然·通讯"),
    ("Science Advances", "科学进展"),
    ("Advanced Materials", "先进材料"),
    ("Advanced Material", "先进材料"),
    ("Joule", "焦耳"),
    ("Solar RRL", "太阳能快报"),
    ("Advanced Fiber materials", "先进纤维材料"),
    ("ACS Applied Energy Materials", "美国化学会应用能源材料"),
    ("ACS Nano", "美国化学会纳米"),
    ("Nano Letters", "纳米快报"),
    ("Nano-Micro letters", "纳微快报"),
    ("Journal of the American Chemical Society", "美国化学会志"),
    ("Chemical Engineering Journal", "化学工程学报"),
    ("ACS Applied Nano Materials", "ACS应用纳米材料"),
    ("Nanoscale", "纳米尺度"),
    ("Chemical Engineering Transactions", "化学工程汇刊"),
    ("Applied Catalysis B: Environment and Energy", "应用催化B：环境与能源"),
    ("Applied Catalysis B: Environmental", "应用催化B：环境"),
    ("Environmental Science & Technology", "环境科学与技术"),
    ("Analytical Chemistry", "分析化学"),
    ("Food Chemistry X", "食品化学X"),
    ("Food Chemistry", "食品化学"),
    ("Food Packaging and Shelf Life", "食品包装与货架期"),
    ("International Journal of Food Science & Technology", "国际食品科学与技术杂志"),
    ("International Journal of Biological Macromolecules", "国际生物大分子杂志"),
    ("European Journal of Medicinal Chemistry", "欧洲药物化学杂志"),
    ("Eur. J. Med. Chem.", "欧洲药物化学杂志"),
    ("Materials Today Bio", "今日材料·生物"),
    ("Materials Today Communications", "今日材料·通讯"),
    ("Journal of Materials Research", "材料研究杂志"),
    ("Journal of Materials Science", "材料科学杂志"),
    ("Bioactive Materials", "生物活性材料"),
    ("Acta Biomaterialia", "生物材料学报"),
    ("Biomaterials", "生物材料"),
    ("Biomedical Technology", "生物医学技术"),
    ("Chemical Communications", "化学通讯"),
    ("Chem Commun", "化学通讯"),
    ("Chinese Chemical Letters", "中国化学快报"),
    ("Chemical Engineering Research and Design", "化学工程研究与设计"),
    ("Journal of Pipeline Systems Engineering and Practice", "管道系统工程与实践"),
    ("Journal of Colloid and Interface Science", "胶体与界面科学杂志"),
    ("Composites Part B: Engineering", "复合材料B：工程"),
    ("Materials & Design", "材料与设计"),
    ("Plant, Cell & Environment", "植物、细胞与环境"),
    ("Molecular Plant Pathology", "分子植物病理学"),
    ("Bioresource Technology", "生物资源技术"),
    ("Microbial Cell Factories", "微生物细胞工厂"),
    ("Korean Journal of Psychology: General", "韩国心理学杂志·综合"),
    ("The Journal of Gene Medicine", "基因医学杂志"),
    ("Nature Water", "自然·水"),
    ("Chemosphere", "化学圈"),
    ("Talanta", "塔兰塔"),
    ("Heliyon", "太阳神"),
    ("Intermetallics", "金属间化合物"),
    ("Horticulturae", "园艺"),
    ("Curr Protoc Cell Biol", "细胞生物学常用实验方案"),
    ("Anal Chem", "分析化学"),
    ("Int. J. Heat. Mass. Transf.", "国际传热传质杂志"),
    ("FirePhysChem", "燃烧物理化学"),
    ("中国食品学报", "中国食品学报"),
    ("食品安全质量检测学报", "食品安全质量检测学报"),
    ("中国安全科学学报", "中国安全科学学报"),
    ("航空学报", "航空学报"),
    ("Journal of Fluid Mechanics", "流体力学杂志"),
    ("Communication Chemistry", "通讯化学"),
    ("Communications Chemistry", "通讯化学"),
    ("The Journal of Chemical Physics", "化学物理杂志"),
    ("Journal of Gerontology Series A", "老年学杂志A辑"),
    ("J Gerontol A Biol Sci", "老年学杂志A辑：生物科学与医学科学"),
    ("BMC Pregnancy and Childbirth", "BMC妊娠与分娩"),
    ("Applied Economics Letters", "应用经济学快报"),
    ("Wearable Electronics", "可穿戴电子"),
    ("Journal of Physics D: Applied Physics", "应用物理杂志D辑"),
    ("Journal of Physics D", "应用物理杂志D辑"),
    ("Asia Pacific Journal of Marketing and Logistics", "亚太市场营销与物流杂志"),
    ("Journal of Contents and Industry", "内容与产业杂志"),
    ("Journal of Controlled Release", "控制释放杂志"),
    ("Biomacromolecules", "生物大分子"),
    ("ACS Applied Materials & Interfaces", "美国化学会应用材料与界面"),
    ("ACS Macro Letters", "美国化学会高分子快报"),
    ("China Working Dog", "中国工作犬业"),
    ("ICML", "国际机器学习大会"),
    ("CVPR", "计算机视觉与模式识别会议"),
    ("AAAI", "人工智能促进协会会议"),
    ("ACL", "计算语言学协会会议"),
    ("International Journal of Molecular Sciences", "国际分子科学杂志"),
    ("Advanced Energy Materials", "先进能源材料"),
    ("Advanced Functional Materials", "先进功能材料"),
    ("Advanced Science", "先进科学"),
    ("Nature Synthesis", "自然·合成"),
    ("Science Bulletin", "科学通报"),
    ("Nano Energy", "纳米能源"),
    ("Biomimetics", "仿生"),
    ("实用口腔医学杂志", "实用口腔医学杂志"),
    ("Cell Rep", "细胞报告"),
    ("Cancer Letters", "癌症快报"),
    ("Journal for ImmunoTherapy of Cancer", "癌症免疫治疗杂志"),
    ("Journal of Immunotherapy Cancer", "癌症免疫治疗杂志"),
    ("J Immunother Cancer", "癌症免疫治疗杂志"),
    ("Frontiers in Immunology", "免疫学前沿"),
    ("Chemical Science", "化学科学"),
    ("Organic Letters", "有机快报"),
    ("Physical Review Letters", "物理评论快报"),
    ("Physical Review B", "物理评论B"),
    ("Physical Review A", "物理评论A"),
    ("Light: Science & Applications", "光：科学与应用"),
    ("Optics Express", "光学快报"),
    ("Separation and Purification Technology", "分离纯化技术"),
    ("Journal of Hazardous Materials", "危险材料杂志"),
    ("Journal of Cleaner Production", "清洁生产杂志"),
    ("Water Research", "水研究"),
    ("Waste Management", "废物管理"),
    ("Pharmacological Research", "药理学研究"),
    ("Pharmacol Res", "药理学研究"),
    ("Phytomedicine", "植物药"),
    ("Acta Pharmacologica Sinica", "中国药理学报"),
    ("Acta Pharmacol Sin", "中国药理学报"),
    ("Journal of Ethnopharmacology", "民族药理学杂志"),
    ("Journal of Ginseng Research", "人参研究杂志"),
    ("Diabetologia", "糖尿病学"),
    ("BMC Public Health", "BMC公共卫生"),
    ("Frontiers in Public Health", "公共卫生前沿"),
    ("Finance Research Letters", "金融研究快报"),
    ("Energy Economics", "能源经济学"),
    ("Applied Geography", "应用地理学"),
    ("Transport Policy", "运输政策"),
    ("Expert Systems with Applications", "专家系统及其应用"),
    ("Computers & Industrial Engineering", "计算机与工业工程"),
    ("IEEE Transactions on Neural Networks and Learning Systems", "电气与电子工程师学会神经网络与学习系统汇刊"),
    ("IEEE Transactions on Wireless Communications", "电气与电子工程师学会无线通信汇刊"),
    ("IEEE Internet of Things Journal", "电气与电子工程师学会物联网杂志"),
    ("IEEE Transactions on Industrial Informatics", "电气与电子工程师学会工业信息学汇刊"),
    ("Journal of Alloys and Compounds", "合金与化合物杂志"),
    ("Ultrasonics Sonochemistry", "超声声化学"),
    ("Green Synthesis and Catalysis", "绿色合成与催化"),
    ("Coordination Chemistry Reviews", "配位化学评论"),
    ("Accounts of Chemical Research", "化学研究评述"),
    ("Journal of the American Chemical Society", "美国化学会志"),
    ("JACS Au", "美国化学会志·金"),
    ("Langmuir", "朗缪尔"),
    ("ACS Omega", "美国化学会综合"),
    ("Dyes and Pigments", "染料与颜料"),
    ("Spectrochimica Acta A", "光谱化学学报A辑"),
    ("Trends in Analytical Chemistry", "分析化学趋势"),
    ("Journal of Chromatography A", "色谱杂志A"),
    ("Food Chemistry", "食品化学"),
    ("Nutrients", "营养素"),
    ("Pharmaceutics", "药剂学"),
    ("iScience", "交叉科学"),
    ("Cell Death & Disease", "细胞死亡与疾病"),
    ("Molecular Carcinogenesis", "分子致癌"),
    ("Journal of Biological Chemistry", "生物化学杂志"),
    ("PLoS One", "公共科学图书馆·综合"),
    ("Heliyon", "赫利永"),
    ("RSC Advances", "英国皇家化学会进展"),
    ("Dalton Transactions", "道尔顿汇刊"),
    ("CrystEngComm", "晶体工程通讯"),
    ("Organic Chemistry Frontiers", "有机化学前沿"),
    ("The Journal of Organic Chemistry", "有机化学杂志"),
    ("Journal of Organic Chemistry", "有机化学杂志"),
    ("Beilstein J. Org. Chem.", "贝尔斯坦有机化学杂志"),
    ("J. Org. Chem.", "有机化学杂志"),
    ("Chem. Eur. J.", "欧洲化学"),
    ("Molecular Biomedicine", "分子生物医学"),
    ("RSC Medicinal Chemistry", "英国皇家化学会药物化学"),
    ("Bioorganic Chemistry", "生物有机化学"),
    ("Chinese Journal of Applied and Environmental Biology", "应用与环境生物学报"),
    ("Chin J Appl Environ Biol", "应用与环境生物学报"),
    ("Chinese Journal of Chemistry", "中国化学"),
    ("Chinese Journal of Catalysis", "催化学报"),
    ("Chinese Physics Letters", "中国物理快报"),
    ("Applied Physics Letters", "应用物理快报"),
    ("Journal of Materials Chemistry C", "材料化学杂志C"),
    ("Journal of Physical Chemistry Letters", "物理化学快报"),
    ("Acta Materialia", "材料学报"),
    ("Journal of Rare Earths", "稀土学报"),
    ("Marine Pollution Bulletin", "海洋污染通报"),
    ("Process Safety and Environmental Protection", "过程安全与环境保护"),
    ("Environmental Science and Pollution Research", "环境科学与污染研究"),
    ("Journal of Environmental Management", "环境管理杂志"),
    ("Bioresource Technology", "生物资源技术"),
    ("International Journal of Hydrogen Energy", "国际氢能杂志"),
    ("Energy & Fuels", "能源与燃料"),
    ("Applied Optics", "应用光学"),
    ("Journal of Optics", "光学杂志"),
    ("Biomedical Optics Express", "生物医学光学快报"),
    ("IEEE Sensors Journal", "电气与电子工程师学会传感器杂志"),
    ("IEEE Communications Letters", "电气与电子工程师学会通信快报"),
    ("IEEE Wireless Communications Letters", "电气与电子工程师学会无线通信快报"),
    ("IEEE Transactions on Communications", "电气与电子工程师学会通信汇刊"),
    ("IEEE Transactions on Instrumentation and Measurement", "电气与电子工程师学会仪器与测量汇刊"),
    ("IEEE Transactions on Intelligent Transportation Systems", "电气与电子工程师学会智能交通系统汇刊"),
    ("Industrial Management & Data Systems", "工业管理与数据系统"),
    ("Managerial and Decision Economics", "管理与决策经济学"),
    ("Journal of Functional Foods", "功能食品杂志"),
    ("Journal of the Science of Food and Agriculture", "食品与农业科学杂志"),
    ("Journal of Veterinary Science", "兽医科学杂志"),
    ("Journal of Dentistry", "牙科杂志"),
    ("Journal of Leukocyte Biology", "白细胞生物学杂志"),
    ("J Leukoc Biol", "白细胞生物学杂志"),
    ("J China Pharm Univ", "中国药科大学学报"),
    ("Methods Mol Biol", "分子生物学方法"),
    ("Curr Protoc", "Current Protocols"),
    ("Neurological Sciences", "神经科学"),
    ("Neurosurgical Review", "神经外科评论"),
    ("Gerontology", "老年医学"),
    ("Workplace Health & Safety", "职业健康与安全"),
    ("Nutrition Research and Practice", "营养研究与实践"),
    ("Human Ecology Research", "人类生态学研究"),
    ("Weed & Turfgrass Science", "杂草与草坪科学"),
    ("Journal of Inorganic Materials", "无机材料学报"),
    ("Journal of Nanoscience and Nanotechnology", "纳米科学与纳米技术杂志"),
    ("Nanoscale Research Letters", "纳米尺度研究快报"),
    ("Advanced Optical Materials", "先进光学材料"),
    ("Advanced Composites and Hybrid Materials", "先进复合材料与杂化材料"),
    ("Advanced Composite and Hybrid Materials", "先进复合材料与杂化材料"),
    ("Chem Catalysis", "化学催化"),
    ("Next Energy", "下一代能源"),
    ("Discover Applied Sciences", "发现·应用科学"),
    ("Ecological Complexity", "生态复杂性"),
    ("Applied Spatial Analysis and Policy", "应用空间分析与政策"),
    ("Environmental Impact Assessment Review", "环境影响评估评论"),
    ("Environmental Science & Policy", "环境科学与政策"),
    ("Environment, Development and Sustainability", "环境、发展与可持续性"),
    ("Water, Air, & Soil Pollution", "水、空气与土壤污染"),
    ("Water International", "国际水杂志"),
    ("Sustainable Futures", "可持续未来"),
    ("Mathematical Problems in Engineering", "工程中的数学问题"),
    ("Journal of Industrial and Engineering Chemistry", "工业与工程化学杂志"),
    ("Journal of Material Cycles and Waste Management", "物料循环与废物管理杂志"),
    ("Journal of Lightwave Technology", "光波技术杂志"),
    ("Journal of Physics: Condensed Matter", "凝聚态物质物理学杂志"),
    ("Physical Review Applied", "物理评论·应用"),
    ("FASEB Journal", "美国实验生物学学会联合会杂志"),
    ("Japanese Dental Science Review", "日本牙科学评论"),
    ("American Journal of Dentistry", "美国牙科杂志"),
    ("Clinical and Experimental Dental Research", "临床与实验牙科研究"),
    ("Shanghai Medical & Pharmaceutical Journal", "上海医药"),
    ("Journal of Traditional and Complementary Medicine", "传统与补充医学杂志"),
    ("Journal of Cell Communication and Signaling", "细胞通讯与信号杂志"),
    ("Phytochemistry", "植物化学"),
    ("Veterinary Orientation", "兽医导向"),
    ("Advanced NanoBiomed Research", "先进纳米生物医学研究"),
    ("Nanoscale and Microscale Thermophysical Engineering", "纳微尺度热物理工程"),
    ("IEEE Journal of Biomedical and Health Informatics", "电气与电子工程师学会生物医学与健康信息学杂志"),
    ("IEEE Journal of Selected Topics in Quantum Electronics", "电气与电子工程师学会量子电子学选题杂志"),
    ("IEEE Journal on Selected Areas in Communications", "电气与电子工程师学会通信选定领域杂志"),
    ("IEEE Trans. Green Communications and Networking", "电气与电子工程师学会绿色通信与网络汇刊"),
]

WORDS = [
    ("large-scale", "大规模"), ("surface-accessible", "表面可及"), ("modification", "修饰"),
    ("confirmation", "确证"), ("protein", "蛋白质"), ("proteins", "蛋白质"), ("structures", "结构"),
    ("structure", "结构"), ("analysis", "分析"), ("method", "方法"), ("methods", "方法"),
    ("novel", "新型"), ("strategy", "策略"), ("strategies", "策略"), ("synthesis", "合成"),
    ("synthetic", "合成"), ("design", "设计"), ("system", "系统"), ("systems", "系统"),
    ("imaging", "成像"), ("fluorescence", "荧光"), ("fluorescent", "荧光"), ("probe", "探针"),
    ("probes", "探针"), ("tumor", "肿瘤"), ("tumour", "肿瘤"), ("cancer", "癌症"),
    ("drug", "药物"), ("drugs", "药物"), ("delivery", "递送"), ("cell", "细胞"), ("cells", "细胞"),
    ("tissue", "组织"), ("bone", "骨"), ("regeneration", "再生"), ("scaffold", "支架"),
    ("scaffolds", "支架"), ("antibacterial", "抗菌"), ("thermal", "热"), ("conductivity", "导"),
    ("polymer", "聚合物"), ("composite", "复合"), ("nanoparticle", "纳米颗粒"),
    ("nanoparticles", "纳米颗粒"), ("electrochemical", "电化学"), ("catalytic", "催化"),
    ("catalysis", "催化"), ("reaction", "反应"), ("organic", "有机"), ("material", "材料"),
    ("materials", "材料"), ("energy", "能源"), ("water", "水"), ("treatment", "处理"),
    ("detection", "检测"), ("identification", "识别"), ("effect", "影响"), ("effects", "影响"),
    ("health", "健康"), ("behavior", "行为"), ("behaviour", "行为"), ("learning", "学习"),
    ("transfer", "迁移"), ("optimization", "优化"), ("framework", "框架"),
    ("experimental", "实验"), ("numerical", "数值"), ("investigation", "研究"),
    ("review", "综述"), ("immunotherapy", "免疫治疗"), ("immune", "免疫"),
    ("gene", "基因"), ("therapy", "治疗"), ("vaccine", "疫苗"), ("liver", "肝脏"),
    ("hepatic", "肝脏"), ("bone", "骨"), ("vascular", "血管"), ("angiogenesis", "血管生成"),
    ("osteogenesis", "成骨"), ("wound", "伤口"), ("healing", "愈合"), ("antibacterial", "抗菌"),
    ("hydrogen", "氢"), ("oxygen", "氧"), ("reduction", "还原"), ("oxidation", "氧化"),
    ("battery", "电池"), ("sensor", "传感器"), ("sensors", "传感器"), ("robot", "机器人"),
    ("algorithm", "算法"), ("model", "模型"), ("models", "模型"), ("prediction", "预测"),
    ("forecasting", "预测"), ("temperature", "温度"), ("microstructure", "微观结构"),
    ("properties", "性能"), ("performance", "性能"), ("high-performance", "高性能"),
    ("selective", "选择性"), ("sustainable", "可持续"), ("functional", "功能"),
    ("mechanism", "机制"), ("mechanisms", "机制"), ("pathway", "通路"), ("signaling", "信号"),
    ("inhibitor", "抑制剂"), ("resistance", "耐药"), ("infection", "感染"),
    ("inflammatory", "炎症"), ("inflammation", "炎症"), ("metabolic", "代谢"),
    ("glucose", "葡萄糖"), ("lipid", "脂质"), ("cholesterol", "胆固醇"),
    ("peptide", "多肽"), ("antibody", "抗体"), ("enzyme", "酶"), ("enzymes", "酶"),
    ("assembly", "组装"), ("self-assembly", "自组装"), ("targeted", "靶向"),
    ("specific", "特异性"), ("dynamic", "动态"), ("monitoring", "监测"),
    ("diagnosis", "诊断"), ("therapeutic", "治疗"), ("clinical", "临床"),
    ("patients", "患者"), ("patient", "患者"), ("human", "人"), ("mouse", "小鼠"),
    ("in vivo", "体内"), ("in vitro", "体外"), ("first author", "第一作者"),
    ("under review", "审稿中"), ("highly cited paper", "高被引论文"),
    ("et al.", "等"), ("et al", "等"),
]


def blank_if_empty(value):
    text = str(value or "").strip()
    if text in {"空", "无", "暂无", "None", "none", "nan"}:
        return ""
    return text


def norm(text):
    text = (text or "").strip().lower()
    text = re.sub(r"\s+", " ", text)
    return text


def stem_of(filename):
    base = filename
    while True:
        root, ext = os.path.splitext(base)
        if ext.lower() in {".pdf", ".docx", ".doc", ".png", ".jpg", ".jpeg"}:
            base = root
        else:
            break
    return re.sub(r"\s*\(\d+\)$", "", base).strip()


def extract_person_key(filename):
    base = stem_of(filename)
    matched = re.match(r"\[\d+\]有cv-[^-]*-([^-]+)", base)
    if matched:
        return matched.group(1).strip()
    matched = re.match(r"【\d+】([^-]+)", base)
    if matched:
        return matched.group(1).strip()
    matched = re.match(r"\d+-(.+)$", base)
    if matched:
        return matched.group(1).strip()
    return base.strip()


def build_name_index():
    index = {}
    for old, new in RENAMES:
        index[norm(stem_of(new))] = extract_person_key(old)
    return index


NAME_INDEX = build_name_index()


def names_for_file(filename):
    stem = stem_of(filename)
    key = NAME_INDEX.get(norm(stem))
    if key:
        return stem, key
    person = extract_person_key(filename)
    return person, person


def cell(row, index):
    if row is None or index >= len(row) or row[index] is None:
        return ""
    return str(row[index]).replace("\r", " ").replace("\n", " ").strip()


def load_people():
    specs = [
        ("英国剑桥", {"姓名": 1, "性别": 2, "出生": 3, "邮箱": 4, "手机": 5, "单位": 7, "职务": 9, "学校": 10, "毕业": 13, "方向": 16}),
        ("澳大利亚悉尼", {"姓名": 1, "性别": 2, "出生": 4, "邮箱": 5, "手机": 6, "单位": 8, "职务": 10, "学校": 11, "毕业": 14, "方向": 17}),
        ("新加坡场", {"姓名": 5, "性别": 6, "出生": 7, "邮箱": 17, "手机": 15, "单位": 11, "职务": 12, "学校": 9, "毕业": 10, "方向": 14, "一作": 20}),
        ("香港&首尔场", {"姓名": 4, "性别": 5, "年龄": 6, "出生": 7, "邮箱": 16, "手机": 14, "单位": 11, "职务": 10, "学校": 9, "毕业": 8, "方向": 12, "一作": 19}),
    ]
    session_name = {"英国剑桥": "英国剑桥", "澳大利亚悉尼": "澳大利亚悉尼", "新加坡场": "新加坡", "香港&首尔场": "韩国·香港"}
    wb = openpyxl.load_workbook(EXCEL_PATH, read_only=True, data_only=True)
    people = []
    for sheet, cols in specs:
        ws = wb[sheet]
        rows = list(ws.iter_rows(values_only=True))
        for row in rows[2:]:
            name = cell(row, cols["姓名"])
            if not name or name in ("姓名", "学者姓名") or name in DROP:
                continue
            rec = {key: cell(row, idx) for key, idx in cols.items()}
            rec["场次"] = session_name[sheet]
            people.append(rec)
    wb.close()
    return people


def parse_year_month(text):
    if not text:
        return None
    matched = re.search(r"(\d{4})\s*[-/\.年]\s*(\d{1,2})", text)
    if matched:
        return int(matched.group(1)), int(matched.group(2))
    matched = re.search(r"(\d{4})", text)
    if matched:
        return int(matched.group(1)), None
    return None


def format_year_month(text):
    parsed = parse_year_month(text)
    if not parsed:
        return translate_plain(text)
    year, month = parsed
    if month:
        return f"{year}年{month}月"
    return f"{year}年"


def calc_age(birth, fallback):
    parsed = parse_year_month(birth)
    if not parsed:
        digits = re.sub(r"\D", "", fallback or "")
        return digits
    year, month = parsed
    month = month or 1
    age = REF_YEAR - year - (1 if REF_MONTH < month else 0)
    return str(age) if age >= 0 else ""


def to_simplified(text):
    if not text:
        return ""
    from zhconv import convert
    return convert(text, "zh-cn")


def format_school(text):
    """毕业学校按来源原文保留，简历写成中文就不改成英文。"""
    return to_simplified(re.sub(r"\s+", " ", text or "").strip(" ，,"))


def translate_plain(text):
    if not text:
        return ""
    cleaned = re.sub(r"\s+", " ", text).strip()
    if cleaned in DIRECTIONS:
        return DIRECTIONS[cleaned]
    for source, target in ORG_REPLACEMENTS:
        cleaned = re.sub(re.escape(source), target, cleaned, flags=re.IGNORECASE)
    cleaned = cleaned.replace("┋", "，")
    cleaned = cleaned.replace("Foodservice", "餐饮服务").replace("Marketing", "市场营销")
    cleaned = cleaned.replace("circRNA", "环状核糖核酸").replace("RNA", "核糖核酸")
    cleaned = cleaned.replace("CAR-T", "嵌合抗原受体T细胞")
    cleaned = cleaned.replace("CO2RR", "二氧化碳还原").replace("CO2", "二氧化碳")
    cleaned = cleaned.replace("MOF", "金属有机框架").replace("OLED", "有机发光二极管")
    cleaned = cleaned.replace("AIDD", "人工智能药物设计").replace("AI", "人工智能")
    return cleaned.strip(" ，,")


def squash(text):
    return re.sub(r"\s+", " ", (text or "")).strip()


DIRECTION_LOOKUP = {squash(key): value for key, value in DIRECTIONS.items()}


def translate_direction(text):
    cleaned = squash(text)
    if cleaned in DIRECTION_LOOKUP:
        return DIRECTION_LOOKUP[cleaned]
    return translate_plain(cleaned)


def work_status(rec):
    job = translate_plain(rec.get("职务", ""))
    unit = translate_plain(rec.get("单位", ""))
    if job and unit:
        if job in unit or unit in job:
            return job if len(job) >= len(unit) else unit
        return f"{job}，{unit}"
    return job or unit


def cjk_ratio(text):
    if not text:
        return 1
    cjk = len(re.findall(r"[\u4e00-\u9fff]", text))
    letters = len(re.findall(r"[A-Za-z]", text))
    total = cjk + letters
    return cjk / total if total else 1


def has_lowercase_word(text):
    return re.search(r"(?<![A-Za-z])[a-z]{3,}\b", text or "") is not None


def looks_like_authors(text):
    body = re.sub(r"\bet\s+al\b", "", text or "", flags=re.IGNORECASE)
    return not has_lowercase_word(body)


def strip_authors(text):
    text = (text or "").strip(" ,;；")
    et_al = re.match(r"^(.*?\bet\s+al\.?,?)\s+", text, flags=re.IGNORECASE)
    if et_al and looks_like_authors(et_al.group(1)) and et_al.end() < 220:
        return text[et_al.end():].strip(" ,;；")
    chinese_authors = re.match(r"^([\u4e00-\u9fff,，、\s]{1,40}等)[\.。,，]\s*", text)
    if chinese_authors:
        return text[chinese_authors.end():].strip(" ,;；")
    rest = text
    token = re.compile(
        r"^(?:"
        r"[A-Z]\.\s*-?\s*[A-Z]\.?\s+[A-Z][\w'’\-]+|"
        r"(?:[A-Z]\.\s*){1,3}[A-Z][\w'’\-]+|"
        r"[A-Z][\w'’\-]+(?:\s+[A-Z]{1,4}\.?)|"
        r"[A-Z][\w'’\-]+"
        r"),?\s+"
    )
    for _ in range(12):
        matched = token.match(rest)
        if not matched:
            break
        piece = matched.group(0)
        following = rest[matched.end():]
        if has_lowercase_word(piece):
            break
        if not re.search(r"[,.]", piece) and not re.fullmatch(r"[A-Z][\w'’\-]+\s+[A-Z]{1,3}\.?\s+", piece):
            break
        next_word = re.match(r"[A-Za-z][A-Za-z'’\-]*", following or "")
        if (
            next_word
            and len(next_word.group(0)) >= 3
            and re.fullmatch(r"[A-Z][a-z'’\-]{5,},?\s+", piece)
        ):
            break
        rest = following
    return rest.strip(" ,;；.*")


def split_papers(text):
    text = text.replace("_x0002_", " ").replace("\u0002", " ")
    text = re.sub(r"https?://\S+", "", text)
    text = re.sub(r"\s+", " ", text).strip()
    bullets = re.split(r"\s*[➢►▸•●·]\s*", text)
    bullets = [part.strip(" ;；") for part in bullets if part and len(part.strip()) > 12]
    if len(bullets) >= 2:
        kept = []
        for part in bullets:
            pieces = re.split(r"(?<=第一作者[）)])\s+(?=[A-Z\u4e00-\u9fff])", part)
            finer = []
            for piece in pieces:
                for poster in (r"(?<=海报展示[）)])\s+(?=[A-Z\u4e00-\u9fff])", r"(?<=墙报[）)])\s+(?=[A-Z\u4e00-\u9fff])"):
                    piece_parts = re.split(poster, piece)
                    if len(piece_parts) > 1:
                        break
                else:
                    piece_parts = [piece]
                finer.extend(piece_parts)
            for piece in finer:
                piece = piece.strip(" ;；")
                if len(piece) <= 12:
                    continue
                if re.search(r"海报展示|墙报", piece) and "第一作者" not in piece and not re.search(
                    r"first author", piece, flags=re.IGNORECASE
                ):
                    continue
                kept.append(piece)
        if kept:
            return kept
    numbered = re.split(r"(?:\[\d{1,2}\]|(?:^|\s)\d{1,2}\s*[\.\)、](?!\d))\s*", text)
    numbered = [part.strip(" ;；") for part in numbered if part and len(part.strip()) > 8]
    if len(numbered) >= 2:
        return numbered
    marked = re.sub(
        r"((?:19|20)\d{2}(?:[;；,，:：]\d[\d–—\-]*)*)\s+(?=[A-Z])",
        r"\1\n",
        text,
    )
    by_year = [part.strip(" ;；") for part in marked.split("\n") if len(part.strip()) > 12]
    if len(by_year) >= 2:
        return by_year
    by_paren = re.split(r"(?<=\(\d{4}\))\s+(?=[A-Z\u4e00-\u9fff])", text)
    by_paren = [part.strip(" ;；") for part in by_paren if part and len(part.strip()) > 12]
    if len(by_paren) >= 2:
        return by_paren
    return [text] if text else []


def find_journal(chunk):
    best_source = ""
    best_label = ""
    for source, target in JOURNALS:
        if len(source) <= 10:
            matched = re.search(r"(?<![A-Za-z])" + re.escape(source) + r"(?![A-Za-z])", chunk, flags=re.IGNORECASE)
        else:
            matched = re.search(re.escape(source), chunk, flags=re.IGNORECASE)
        if matched and len(source) > len(best_source):
            best_source = source
            best_label = target
    return best_source, best_label


def extract_title(chunk, journal_source):
    text = re.sub(r"https?://\S+", " ", chunk)
    text = re.sub(r"\([^)]*(?:IF|Q\d|SCI|TOP|一区|二区|三区|四区|Nature Index)[^)]*\)", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"\s+", " ", text).strip()
    if journal_source:
        found = re.search(re.escape(journal_source), text, flags=re.IGNORECASE)
        head = text[:found.start()] if found else text
    else:
        head = re.sub(r",?\s*[A-Z][\w.&:;/\- ]{2,50}\s+\d+\s*\((?:19|20)\d{2}\)\s*\d*.*$", " ", text)
    head = re.sub(r"\[J\]", " ", head, flags=re.IGNORECASE)
    head = re.sub(r"\((?:19|20)\d{2}\)", " ", head)
    head = strip_authors(head)
    head = re.sub(r"\s+", " ", head).strip(" ,;；.。")
    if len(head) < 8:
        return ""
    if journal_source and head.lower() == journal_source.lower():
        return ""
    if re.fullmatch(r"[（(].{0,40}[）)]", head):
        return ""
    words = re.findall(r"[A-Za-z]{3,}|[\u4e00-\u9fff]{2,}", head)
    if len(words) < 3 and not re.search(r"[\u4e00-\u9fff]", head):
        return ""
    if not re.search(r"[\u4e00-\u9fff]", head) and not has_lowercase_word(head) and len(words) < 4:
        return ""
    return head


def restore_journal_spacing(chunk):
    text = chunk or ""
    for source, _target in sorted(JOURNALS, key=lambda item: len(re.sub(r"[^A-Za-z]", "", item[0])), reverse=True):
        letters = re.sub(r"[^A-Za-z]", "", source)
        if len(letters) < 16:
            continue
        pattern = r"\s*".join(re.escape(letter) for letter in letters)
        text = re.sub(pattern, source, text, count=1, flags=re.IGNORECASE)
    return text


def render_chinese_paper(chunk, index):
    if cjk_ratio(chunk) < 0.45 or len(re.findall(r"[\u4e00-\u9fff]", chunk)) < 8:
        return ""
    year_match = re.search(r"(19|20)\d{2}", chunk)
    year = year_match.group(0) if year_match else ""
    body = re.sub(r"\s*(?:19|20)\d{2}\s*$", "", chunk).strip(" ;；")
    parts = re.split(r"[\.。．]", body, maxsplit=1)
    if len(parts) == 1:
        parts = re.split(r"[：:]", body, maxsplit=1)
    title = tidy_title(parts[0])
    journal = ""
    if len(parts) > 1:
        journal = re.split(r"[，,]", parts[1])[0]
        journal = re.sub(r"[（(].*", "", journal).strip(" ：:.;；")
        journal = re.sub(r"\s+\d.*$", "", journal).strip()
    if re.search(r"[：:]", title):
        left, right = re.split(r"[：:]", title, maxsplit=1)
        if len(left.strip()) >= 6 and re.search(r"[\u4e00-\u9fff]{2,}", right):
            title = left.strip()
            if not re.search(r"[\u4e00-\u9fff]{2,}", journal):
                journal = re.split(r"[，,]", right)[0].strip(" ：:.;；")
                journal = re.sub(r"\s+\d.*$", "", journal).strip()
    if len(title) < 6 or not re.search(r"[\u4e00-\u9fff]", title):
        return ""
    bits = ["第一作者"]
    if year:
        bits.append(f"{year}年")
    bits.append("论文名：" + title)
    if journal and re.search(r"[\u4e00-\u9fff]{2,}", journal) and journal not in title:
        bits.append(f"刊物《{journal}》")
    return f"{index}. " + "，".join(bits) + "。"


def render_paper(chunk, index):
    chunk = restore_journal_spacing(chunk)
    chunk = re.sub(r"\s+", " ", chunk).strip(" ;；")
    chunk = re.sub(r"^\d{1,2}\s*[\.\)、]\s*", "", chunk)
    if not chunk or chunk in {"未传简历", "无", "暂无", "无简历", "空", "空。"}:
        return ""
    if re.fullmatch(r"[（(][^）)]{0,40}[）)]", chunk):
        return ""
    year = ""
    year_match = re.search(r"(19|20)\d{2}", chunk)
    if year_match:
        year = year_match.group(0)
    journal_source, journal = find_journal(chunk)
    title = ""
    if not (cjk_ratio(chunk) > 0.55 and not re.search(r"[A-Za-z]{6,}", chunk) and "等" not in chunk):
        title = extract_title(chunk, journal_source)
    if (
        not title
        and cjk_ratio(chunk) > 0.55
        and len(re.findall(r"[\u4e00-\u9fff]", chunk)) >= 8
        and not re.search(r"[A-Za-z]{6,}", chunk)
    ):
        cleaned = re.sub(r"\s+", " ", chunk).strip()
        if not cleaned.startswith("第一作者"):
            cleaned = "第一作者。" + cleaned
        return f"{index}. {cleaned}"
    if title and journal and (title == journal or journal in title):
        title = ""
    if title and not re.search(r"[\u4e00-\u9fff]", title) and len(re.findall(r"[A-Za-z]{3,}", title)) < 3:
        title = ""
    if not title and not journal:
        return ""
    bits = ["第一作者"]
    if year:
        bits.append(f"{year}年")
    if title:
        bits.append("论文名：" + title)
    if journal:
        bits.append(f"刊物《{journal}》")
    if re.search(r"\breview\b", chunk, flags=re.IGNORECASE) and not re.search(
        r"review in progress|under review|manuscript review|in review|peer review",
        chunk,
        flags=re.IGNORECASE,
    ):
        bits.append("综述")
    if "审稿" in chunk or re.search(
        r"under review|review in progress|manuscript review|in review|accepted for publication",
        chunk,
        flags=re.IGNORECASE,
    ):
        bits.append("审稿中")
    if re.search(r"专利|\bpatent\b", chunk, flags=re.IGNORECASE):
        bits.append("专利")
    return f"{index}. " + "，".join(bits) + "。"


def render_chinese_listing(chunk, index):
    matched = re.match(
        r"((?:19|20)\d{2})\s*[\.。]\s*(.+?)\s*[\.。]\s*([^.]{2,40})",
        chunk or "",
    )
    if not matched or not re.search(r"[\u4e00-\u9fff]{4,}", matched.group(2)):
        return ""
    title = tidy_title(matched.group(2))
    journal = re.sub(r"[（(].*", "", matched.group(3)).strip(" .。,，")
    if len(title) < 6:
        return ""
    bits = ["第一作者", f"{matched.group(1)}年", "论文名：" + title]
    if journal and re.search(r"[\u4e00-\u9fffA-Za-z]", journal):
        bits.append(f"刊物《{journal}》")
    return f"{index}. " + "，".join(bits) + "。"


def tidy_title(title):
    title = re.sub(r"^(?:19|20)\d{2}\s*[\.。]\s*", "", title or "")
    title = re.sub(r"\s*(?:IF|JIF|影响因子)\s*[:：].*$", "", title, flags=re.IGNORECASE)
    title = re.sub(r"\s*\(?10\.\d{4,}\S*\)?", "", title)
    title = re.sub(r"\s+", " ", title).strip()
    pieces = re.split(r"(?<=[a-z]{4})\.\s+(?=[A-Z])", title, maxsplit=1)
    title = pieces[0]
    pieces = re.split(r"[.。．]\s*(?=[\u4e00-\u9fff])", title, maxsplit=1)
    if len(pieces) == 2 and re.search(r"学报|期刊|杂志|合金|科学|化学|19\d{2}|20\d{2}", pieces[1]):
        title = pieces[0]
    title = re.sub(r"\s*\((?:doi|DOI|Doi|IF|JIF)[^)]*\)\s*$", "", title)
    title = re.sub(r"\s*\([A-Za-z][^)]{1,40}\)\s*$", "", title)
    title = re.sub(r"\s*\(\s*$", "", title)
    title = re.sub(r"\s*[（(][^）)]*[\u4e00-\u9fff][^）)]*[）)]", " ", title)
    title = re.sub(r"\s*\([^)]*(?:shared first authorship|review in progress|under review|manuscript review)[^)]*\)", "", title, flags=re.IGNORECASE)
    pieces = re.split(r"\.\s+(?=[A-Z])", title, maxsplit=1)
    if len(pieces) == 2 and re.search(r"\d", pieces[1]) and len(pieces[0]) > 20:
        title = pieces[0]
    title = re.sub(r"\s+\bpatent\b\s*$", "", title, flags=re.IGNORECASE)
    title = re.sub(r",\s*(?:[A-Z][A-Za-z]{0,14}\.?\s*){1,6}$", "", title)
    title = re.sub(r"\s*\.?\s*\[[^\]]*Thesis[^\]]*\]", "", title, flags=re.IGNORECASE)
    title = re.sub(r"[\.。]?\s*(?:19|20)\d{2}(?:\s+(?:19|20)\d{2})*\s*$", "", title)
    title = re.sub(r",?\s*\d{1,4}\s*,\s*\d{2,5}\s*[-–]\s*\d{2,5}.*$", "", title)
    title = re.sub(r"(?<=[\u4e00-\u9fff])(?=[A-Za-z0-9])", " ", title)
    title = re.sub(r"(?<=[A-Za-z0-9])(?=[\u4e00-\u9fff])", " ", title)
    title = re.sub(r"\s+", " ", title)
    return title.strip(" .。,，;；(")


def tidy_rendered_line(line):
    matched = re.search(r"论文名：([^，。]+)", line or "")
    if not matched:
        return line
    title = tidy_title(matched.group(1))
    if not title:
        return line
    return line[:matched.start(1)] + title + line[matched.end(1):]


def paper_title(line):
    matched = re.search(r"论文名：(.+?)(?:，刊物|，综述|，审稿中|，专利|。|$)", line or "")
    return matched.group(1).strip() if matched else ""


def drop_truncated_duplicates(items):
    cores = [re.sub(r"[^a-z0-9\u4e00-\u9fff]", "", paper_title(line).lower()) for line in items]
    kept = []
    for index, line in enumerate(items):
        this = cores[index]
        drop = False
        for other_index, other in enumerate(cores):
            if other_index == index or not this or not other:
                continue
            shared = 0
            for left, right in zip(this, other):
                if left != right:
                    break
                shared += 1
            shorter = min(len(this), len(other))
            if shared < 24 or shared / shorter < 0.8:
                continue
            other_has_journal = "刊物《" in items[other_index]
            this_has_journal = "刊物《" in line
            if other_has_journal and not this_has_journal:
                drop = True
                break
            if not this_has_journal and not other_has_journal and len(other) > len(this) + 3 and shared == len(this):
                drop = True
                break
        if not drop:
            kept.append(line)
    return kept


def line_journal_year(line):
    year_match = re.search(r"((?:19|20)\d{2})\s*年", line or "") or re.search(
        r"[（(]((?:19|20)\d{2})[）)]", line or ""
    )
    year = year_match.group(1) if year_match else ""
    journal_match = re.search(r"《([^》]+)》", line or "")
    journal = journal_match.group(1) if journal_match else ""
    if not journal:
        bare = re.search(r"([\u4e00-\u9fff]{2,20}(?:学报|杂志|报告))", line or "")
        journal = bare.group(1) if bare else ""
    return journal, year


def drop_journal_stubs(items):
    """只有期刊和年份、没有论文名的条目，如果同一期刊同年已有正文，就删掉。"""
    covered = set()
    for line in items:
        if not paper_title(line):
            continue
        journal, year = line_journal_year(line)
        if journal and year:
            covered.add((journal, year))
    kept = []
    for line in items:
        if paper_title(line):
            kept.append(line)
            continue
        journal, year = line_journal_year(line)
        if journal and year and (journal, year) in covered:
            continue
        kept.append(line)
    return kept


def title_is_only_journals(title):
    text = title or ""
    text = re.sub(r"(?:19|20)\d{2}", " ", text)
    for source, label in sorted(JOURNALS, key=lambda item: len(item[0]), reverse=True):
        if len(source) >= 8:
            text = re.sub(re.escape(source), " ", text, flags=re.IGNORECASE)
        if len(label) >= 2:
            text = text.replace(label, " ")
    words = [
        word for word in re.findall(r"[A-Za-z]{3,}|[\u4e00-\u9fff]{2,}", text)
        if word.lower() not in {"the", "of", "and", "for", "in"}
    ]
    return len(words) < 3


def drop_journal_list_titles(items):
    """论文名只是期刊和年份时，同年已有真正的论文，就把这整条删掉。"""
    real_years = set()
    for line in items:
        title = paper_title(line)
        if not title or title_is_only_journals(title):
            continue
        year = re.search(r"((?:19|20)\d{2})年", line)
        if year:
            real_years.add(year.group(1))
    kept = []
    for line in items:
        title = paper_title(line)
        year = re.search(r"((?:19|20)\d{2})年", line)
        if title and title_is_only_journals(title) and year and year.group(1) in real_years:
            continue
        kept.append(line)
    return kept


def merge_first_author_summary(existing, chunks):
    from papers import polish_chunk

    items = []
    seen = set()

    def add(line):
        cleaned = tidy_rendered_line((line or "").strip())
        key_source = cleaned
        title = re.search(r"论文名：([^，。]+)", cleaned)
        if title:
            key_source = title.group(1)
        key = re.sub(r"[^a-z0-9\u4e00-\u9fff]", "", key_source.lower())[:80]
        if not key or key in seen:
            return
        seen.add(key)
        items.append(cleaned)

    for chunk in chunks:
        polished = polish_chunk(chunk)
        line = render_chinese_paper(polished, len(items) + 1)
        if not line:
            line = render_chinese_listing(polished, len(items) + 1)
        if not line:
            line = render_paper(polished, len(items) + 1)
        if line:
            add(line)
    if existing and not existing.startswith("未提供"):
        for line in existing.splitlines():
            if re.match(r"\d+\.\s", line.strip()):
                add(line)
    if not items:
        return existing or "未提供第一作者论文信息"
    items = drop_truncated_duplicates(items)
    items = drop_journal_stubs(items)
    items = drop_journal_list_titles(items)
    body = []
    for index, line in enumerate(items[:20], 1):
        body.append(re.sub(r"^\d+\.", f"{index}.", line.strip(), count=1))
    return f"第一作者论文共{len(body)}篇：\n" + "\n".join(body)


def research_summary(raw):
    text = (raw or "").strip()
    if not text or text in {"未传简历", "无", "暂无", "无简历", "空", "空。"}:
        return "未提供第一作者论文信息"
    items = []
    for chunk in split_papers(text):
        line = render_paper(chunk, len(items) + 1)
        if line:
            items.append(line)
        if len(items) >= 12:
            break
    if not items:
        return "未提供第一作者论文信息"
    return f"第一作者论文共{len(items)}篇：\n" + "\n".join(items)


def build_record(rec, display_name):
    return {
        "name": display_name,
        "gender": "男" if rec.get("性别") in {"男", "Male", "M"} else "女" if rec.get("性别") in {"女", "Female", "F"} else (rec.get("性别") or ""),
        "age": calc_age(rec.get("出生", ""), rec.get("年龄", "")),
        "birth_date": format_year_month(rec.get("出生", "")),
        "phd_graduation": format_year_month(rec.get("毕业", "")),
        "phd_school": format_school(rec.get("学校", "")),
        "research_direction": to_simplified(blank_if_empty(translate_direction(rec.get("方向", "")))),
        "work_status": to_simplified(blank_if_empty(work_status(rec))),
        "contact": blank_if_empty(rec.get("手机", "")),
        "email": blank_if_empty(rec.get("邮箱", "")),
        "research_summary": to_simplified(research_summary(rec.get("一作", ""))),
    }


FILE_ONLY = {
    "Bingxin Chu": {
        "gender": "",
        "age": "32",
        "birth_date": "1994年1月",
        "phd_graduation": "2024年6月",
        "phd_school": "EPFL",
        "research_direction": "非线性光学、光散射、胶体纳米颗粒与生物光子学",
        "work_status": "瑞士国家科学基金会博士后，剑桥大学纳米光子学中心",
        "contact": "(+44) 07375759173",
        "email": "chubingxin0121@gmail.com",
        "research_summary": "第一作者论文共2篇：\n1. 第一作者，2026年，论文名：Transient Formation of Supramolecular Complexes Between Hyaluronan and Oligopeptides at Submicromolar Concentration，刊物《通讯化学》。\n2. 第一作者，2023年，论文名：Size dependence of second-harmonic scattering from nanoparticles: Disentangling surface and electrostatic contributions，刊物《化学物理杂志》。",
    },
    "Jiayin Hong": {
        "gender": "",
        "age": "",
        "birth_date": "",
        "phd_graduation": "2020年1月",
        "phd_school": "北京大学",
        "research_direction": "计算生物学、多组学与基因调控",
        "work_status": "威康桑格研究所生成与合成基因组学项目",
        "contact": "(+44) 7410 942 128",
        "email": "jh58@sanger.ac.uk",
        "research_summary": "未提供可单独核对的第一作者论文信息",
    },
    "Jingyu Chen": {
        "gender": "女",
        "age": "",
        "birth_date": "",
        "phd_graduation": "2025年6月",
        "phd_school": "University of Cambridge",
        "research_direction": "生态音乐学（作曲）",
        "work_status": "英国作曲家",
        "contact": "(+44) 7477 397966",
        "email": "jc2477@cam.ac.uk",
        "research_summary": "未提供第一作者论文信息",
    },
    "Rui Yang": {
        "gender": "",
        "age": "",
        "birth_date": "",
        "phd_graduation": "2030年1月（预计）",
        "phd_school": "University of Cambridge",
        "research_direction": "合成生物学与神经科学",
        "work_status": "在读博士，剑桥大学化学系",
        "contact": "+44 7880929096",
        "email": "ry313@cam.ac.uk",
        "research_summary": "未提供第一作者论文信息",
    },
    "Rumeng Wang": {
        "gender": "",
        "age": "",
        "birth_date": "",
        "phd_graduation": "2024年",
        "phd_school": "华中科技大学",
        "research_direction": "电气工程",
        "work_status": "博士后研究员，剑桥大学工程系",
        "contact": "+44 7438443454",
        "email": "rw717@cam.ac.uk",
        "research_summary": "未提供可单独核对的第一作者论文信息",
    },
    "Ruoyu Miao": {
        "gender": "",
        "age": "",
        "birth_date": "",
        "phd_graduation": "2022年9月",
        "phd_school": "University of Manchester",
        "research_direction": "生物统计学、妊娠并发症的机器学习筛查",
        "work_status": "研究员，剑桥大学妇产科系与医学研究理事会生物统计学单位",
        "contact": "(+44) 07849859148",
        "email": "rm2138@cam.ac.uk",
        "research_summary": "未提供可单独核对的第一作者论文信息",
    },
    "Wen Wang": {
        "gender": "",
        "age": "",
        "birth_date": "",
        "phd_graduation": "在读（2022年10月起）",
        "phd_school": "University of Essex",
        "research_direction": "社会生物学与社会流行病学",
        "work_status": "在读博士，埃塞克斯大学社会与经济研究所",
        "contact": "",
        "email": "",
        "research_summary": "第一作者论文共2篇：\n1. 第一作者，2026年，论文名：Assessment of multidimensional measures of aging cross-sectionally and longitudinally across the entire adult age span in the United Kingdom，刊物《老年学杂志A辑：生物科学与医学科学》。\n2. 第一作者，2023年，论文名：A pilot study of Kangaroo mother care in early essential newborn care in resource-limited areas of China: the facilitators and barriers to implementation，刊物《BMC妊娠与分娩》。",
    },
    "Wenjie Hou": {
        "gender": "",
        "age": "",
        "birth_date": "",
        "phd_graduation": "2027年7月（预计）",
        "phd_school": "复旦大学",
        "research_direction": "生物医学工程、脑启发智能",
        "work_status": "在读博士，复旦大学类脑智能科学与技术研究院；剑桥大学精神病学系联合培养",
        "contact": "",
        "email": "wjhou@m.fudan.edu.cn",
        "research_summary": "未提供第一作者论文信息",
    },
    "Xiaolu Wang": {
        "gender": "",
        "age": "",
        "birth_date": "",
        "phd_graduation": "2024年2月",
        "phd_school": "University of Sheffield",
        "research_direction": "建筑学、历史建筑",
        "work_status": "博士后研究员，哈德斯菲尔德大学",
        "contact": "+44 (0)7419 822786",
        "email": "x.wang2@hud.ac.uk",
        "research_summary": "未提供可单独核对的第一作者论文信息",
    },
    "Xijin Chen": {
        "gender": "",
        "age": "",
        "birth_date": "",
        "phd_graduation": "2024年",
        "phd_school": "University of Cambridge",
        "research_direction": "生物统计学、肿瘤学剂量探索试验设计",
        "work_status": "剑桥大学医学研究理事会生物统计学单位",
        "contact": "",
        "email": "xijin.chen@mrc-bsu.cam.ac.uk",
        "research_summary": "未提供可单独核对的第一作者论文信息",
    },
    "Xingyu Zhou": {
        "gender": "",
        "age": "",
        "birth_date": "",
        "phd_graduation": "在读（2023年起）",
        "phd_school": "University of Cambridge",
        "research_direction": "应用数学与理论物理、分层剪切流混合",
        "work_status": "在读博士，剑桥大学应用数学与理论物理系",
        "contact": "+44 7918737368",
        "email": "xz419@cam.ac.uk",
        "research_summary": "第一作者论文共1篇：\n1. 第一作者，2025年，论文名：A Lagrangian view of mixing in stratified shear flows，刊物《流体力学杂志》，已接收。",
    },
    "Yiyang Gu": {
        "gender": "",
        "age": "",
        "birth_date": "",
        "phd_graduation": "在读（2025年10月起）",
        "phd_school": "University of Cambridge",
        "research_direction": "小分子核糖核酸降解剂",
        "work_status": "在读博士，剑桥大学化学系",
        "contact": "",
        "email": "",
        "research_summary": "未提供第一作者论文信息",
    },
    "Yunyue Wang": {
        "gender": "",
        "age": "",
        "birth_date": "",
        "phd_graduation": "在读（2024年10月起）",
        "phd_school": "University of Cambridge",
        "research_direction": "毒理学",
        "work_status": "在读博士，剑桥大学医学研究理事会毒理学单位",
        "contact": "(+44) 07825944387",
        "email": "yw669@cam.ac.uk",
        "research_summary": "未提供第一作者论文信息",
    },
    "Yuqing Yang": {
        "gender": "",
        "age": "",
        "birth_date": "",
        "phd_graduation": "",
        "phd_school": "",
        "research_direction": "应用语言学与二语习得",
        "work_status": "硕士，牛津大学教育系（2023年10月至2024年10月）",
        "contact": "(+86) 15966063412",
        "email": "yuqingyang1101@outlook.com",
        "research_summary": "未提供第一作者论文信息",
    },
    "Zhongyi (Zachary) Liang": {
        "gender": "",
        "age": "",
        "birth_date": "",
        "phd_graduation": "在读（2024年10月起）",
        "phd_school": "University of Cambridge",
        "research_direction": "生物化学、蛋白质工程",
        "work_status": "在读博士，剑桥大学生物化学专业",
        "contact": "+44 07712490434",
        "email": "zl566@cam.ac.uk",
        "research_summary": "未提供第一作者论文信息",
    },
    "董宣琪": {
        "gender": "男",
        "age": "",
        "birth_date": "",
        "phd_graduation": "在读（2025年9月起）",
        "phd_school": "University of Cambridge",
        "research_direction": "物理学、有机半导体载流子输运",
        "work_status": "在读博士，剑桥大学物理系",
        "contact": "+86 15988370777",
        "email": "xuanqi.dong23@outlook.com",
        "research_summary": "未提供第一作者论文信息",
    },
}


def file_only_record(name):
    extra = FILE_ONLY.get(name, {})
    record = empty_record(name)
    record.update({key: value for key, value in extra.items() if value or key == "gender"})
    return record


def empty_record(name):
    return {
        "name": name,
        "gender": "",
        "age": "",
        "birth_date": "",
        "phd_graduation": "",
        "phd_school": "",
        "research_direction": "",
        "work_status": "",
        "contact": "",
        "email": "",
        "research_summary": "未提供第一作者论文信息",
    }


def with_resume_file(record, filename):
    from papers import extract_text, matching_papers

    path = os.path.join(RESUME_DIR, filename)
    if not filename.lower().endswith(RESUME_EXTS) or not os.path.isfile(path):
        return record
    chunks = matching_papers(extract_text(path), record["name"])
    if chunks:
        record["research_summary"] = to_simplified(merge_first_author_summary(record["research_summary"], chunks))
    return record


def refresh_saved_papers(only_names=None):
    from papers import extract_text, matching_papers

    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    rows = conn.execute(
        "SELECT id, name, research_summary FROM resumes WHERE user_id IS NULL"
    ).fetchall()
    by_name = {}
    for row in rows:
        by_name.setdefault(row["name"], []).append(row)
    grouped = {}
    if os.path.isdir(RESUME_DIR):
        for filename in sorted(os.listdir(RESUME_DIR)):
            if filename.lower().endswith(".xlsx"):
                continue
            display, _key = names_for_file(filename)
            grouped.setdefault(display, []).append(filename)
    people = {norm(rec["姓名"]): rec for rec in load_people()}
    changed = 0
    stamp = now_text()
    for name, filenames in grouped.items():
        if only_names is not None and name not in only_names:
            continue
        targets = by_name.get(name) or []
        if not targets:
            continue
        _display, key = names_for_file(filenames[0])
        if name in FILE_ONLY and FILE_ONLY[name].get("research_summary"):
            base = FILE_ONLY[name]["research_summary"]
        else:
            rec = people.get(norm(key))
            base = research_summary(rec.get("一作", "") if rec else "")
        chunks = []
        for filename in filenames:
            if not filename.lower().endswith(RESUME_EXTS):
                continue
            chunks.extend(matching_papers(extract_text(os.path.join(RESUME_DIR, filename)), name))
        summary = to_simplified(merge_first_author_summary(base, chunks))
        for row in targets:
            if summary == (row["research_summary"] or ""):
                continue
            conn.execute(
                "UPDATE resumes SET research_summary = ?, updated_at = ? WHERE id = ? AND user_id IS NULL",
                (summary, stamp, row["id"]),
            )
            changed += 1
    conn.commit()
    conn.close()
    return changed


def collect_records():
    people = load_people()
    by_key = {}
    for rec in people:
        by_key.setdefault(norm(rec["姓名"]), rec)
    used = set()
    records = []
    grouped = {}
    order = []
    dropped = {norm(name) for name in DROP}
    if os.path.isdir(RESUME_DIR):
        for filename in sorted(os.listdir(RESUME_DIR)):
            if filename.lower().endswith(".xlsx"):
                continue
            display, key = names_for_file(filename)
            if norm(key) in dropped or norm(display) in dropped:
                continue
            marker = norm(key)
            if marker not in grouped:
                grouped[marker] = {"display": display, "key": key, "files": []}
                order.append(marker)
            grouped[marker]["files"].append(filename)
    for marker in order:
        item = grouped[marker]
        display = item["display"]
        record = None
        if marker in by_key and marker not in used:
            record = build_record(by_key[marker], display)
            used.add(marker)
        elif marker not in by_key and norm(display) not in {norm(row["name"]) for row in records}:
            record = file_only_record(display)
        if record is not None:
            for filename in item["files"]:
                record = with_resume_file(record, filename)
            records.append(record)
    missing = []
    for rec in people:
        marker = norm(rec["姓名"])
        if marker in used:
            continue
        records.append(build_record(rec, rec["姓名"]))
        missing.append(rec["姓名"])
        used.add(marker)
    return records, missing


def now_text():
    return datetime.now().strftime("%Y-%m-%d %H:%M")


def save(records):
    conn = sqlite3.connect(DB_PATH)
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL CHECK(role IN ('admin', 'user')),
            created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS resumes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER UNIQUE,
            name TEXT NOT NULL,
            gender TEXT DEFAULT '',
            age TEXT DEFAULT '',
            birth_date TEXT DEFAULT '',
            phd_graduation TEXT DEFAULT '',
            phd_school TEXT DEFAULT '',
            research_direction TEXT DEFAULT '',
            work_status TEXT DEFAULT '',
            contact TEXT DEFAULT '',
            email TEXT DEFAULT '',
            research_summary TEXT DEFAULT '',
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            FOREIGN KEY(user_id) REFERENCES users(id)
        );
        """
    )
    if conn.execute("SELECT id FROM users WHERE username = 'admin'").fetchone() is None:
        conn.execute(
            "INSERT INTO users (username, password_hash, role, created_at) VALUES ('admin', ?, 'admin', ?)",
            (generate_password_hash("admin123"), now_text()),
        )
    conn.execute("DELETE FROM resumes WHERE user_id IS NULL")
    stamp = now_text()
    for rec in records:
        conn.execute(
            """
            INSERT INTO resumes (
                name, gender, age, birth_date, phd_graduation, phd_school,
                research_direction, work_status, contact, email, research_summary,
                created_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                rec["name"], rec["gender"], rec["age"], rec["birth_date"], rec["phd_graduation"],
                rec["phd_school"], rec["research_direction"], rec["work_status"], rec["contact"],
                rec["email"], rec["research_summary"], stamp, stamp,
            ),
        )
    conn.commit()
    conn.close()


def main():
    records, missing = collect_records()
    save(records)
    print("imported", len(records))
    print("unmatched excel", len(missing))
    for name in missing:
        print(" -", name)
    sample = next(item for item in records if item["name"] in {"Yun Xiong", "熊云", "Yuelin Yao", "Xiaolu Zhang"})
    print("---SAMPLE---")
    for key, value in sample.items():
        print(key, ":", str(value)[:240])


if __name__ == "__main__":
    main()
