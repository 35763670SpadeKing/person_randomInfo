# -*- coding: utf-8 -*-
import datetime
import os
import random

import openpyxl

# 默认生成配置
DEFAULT_ZHEJIANG_RATIO = 0.9
DEFAULT_NUM_RECORDS = 1000
COLUMNS = (
    "Name", "Gender", "ID Card", "Education", "Occupation", "Married", "Zip Code", "Address", "户籍地址",
    "License Plate", "Mobile Number", "Bank Card", "Credit Card", "Email", "IP Address", "Time"
)

# 职业词库（按年龄段与现实占比加权）
YOUNG_OCCUPATIONS = (
    ("公司职员", 12), ("销售代表", 10), ("客服专员", 8), ("电商运营", 9),
    ("网店店主", 6), ("软件工程师", 6), ("平面设计", 5), ("会计", 5),
    ("出纳", 4), ("行政专员", 5), ("文员", 6), ("采购员", 4),
    ("外贸业务员", 5), ("外卖骑手", 7), ("快递员", 6), ("餐饮店员", 7),
    ("导购员", 6), ("超市收银员", 5), ("工厂普工", 8), ("美容美发师", 4),
    ("网约车司机", 3), ("房产中介", 4), ("保险顾问", 3), ("银行柜员", 3),
    ("中小学教师", 4), ("医护人员", 4), ("自由职业者", 6),
)

ADULT_OCCUPATIONS = (
    ("公司职员", 11), ("销售代表", 9), ("个体工商户", 11), ("电商运营", 7),
    ("网店店主", 6), ("会计", 6), ("出纳", 4), ("行政专员", 5),
    ("客服专员", 5), ("文员", 5), ("采购员", 4), ("外贸业务员", 5),
    ("工厂普工", 9), ("车间主管", 4), ("部门经理", 4), ("快递员", 6),
    ("外卖骑手", 5), ("网约车司机", 6), ("货车司机", 5), ("餐饮店员", 5),
    ("厨师", 4), ("导购员", 5), ("超市收银员", 4), ("电工", 4),
    ("水电维修工", 4), ("装修工人", 5), ("保安", 4), ("保洁员", 4),
    ("美容美发师", 3), ("软件工程师", 5), ("平面设计", 3), ("房产中介", 4),
    ("保险顾问", 3), ("银行柜员", 3), ("中小学教师", 4), ("医护人员", 4),
    ("基层公务员", 3), ("社区工作者", 3), ("律师", 2), ("自由职业者", 5),
    ("务农人员", 4),
)

SENIOR_OCCUPATIONS = (
    ("退休人员", 58), ("务农人员", 15), ("个体工商户", 10),
    ("保洁员", 7), ("保安", 6), ("自由职业者", 4),
)

MARITAL_STATUSES = ("已婚", "未婚", "离异", "丧偶")
# 主流银行 19 位银联借记卡真实 6 位 BIN 前缀（工行、建行、农行、中行、交行、邮储）
BANK_CARD_BINS = (
    "622202", "621226",  # 工商银行
    "622700", "621700",  # 建设银行
    "622848",            # 农业银行
    "621661",            # 中国银行
    "622260", "622262",  # 交通银行
    "622150", "621799",  # 邮储银行
)

# 姓氏字典：涵盖全国高频大姓及常见传统单姓（自动去重并保留顺序）
SURNAMES = "".join(dict.fromkeys(
    "王李张刘陈杨黄赵周吴徐孙胡朱高林何郭马罗梁宋郑谢韩唐冯于董萧程曹袁邓许傅沈曾彭吕"
    "苏卢蒋蔡贾丁魏薛叶阎余潘杜戴夏钟汪田任姜范方石姚谭廖邹熊金陆郝孔白崔康毛邱秦江史"
    "顾侯邵孟龙万段雷钱汤尹黎易常武乔贺赖龚文庞樊兰殷施陶洪翟安颜倪严牛温芦季俞章鲁葛"
    "伍韦申尤毕聂丛焦向柳邢路岳齐沿梅莫庄辛管祝左涂谷祁时舒耿牟卜肖詹关苗凌费纪靳盛童"
    "欧甄项曲成游阳裴席卫查屈鲍位覃霍翁隋植甘景薄单包司柏宁柯阮桂闵解强柴华车冉房边"
    "褚戚喻水窦奚郎昌凤花酆廉岑滕邬乐皮卞元平穆禹狄米贝明臧计伏谈茅蓝麻娄危骆刁"
))
COMPOUND_SURNAMES = (
    "欧阳", "太史", "端木", "上官", "司马", "东方", "独孤", "南宫", "万俟", "闻人",
    "夏侯", "诸葛", "尉迟", "公羊", "赫连", "澹台", "皇甫", "宗政", "濮阳", "公冶",
    "太叔", "申屠", "公孙", "慕容", "仲孙", "钟离", "长孙", "宇文", "司徒", "鲜于",
    "司空", "闾丘", "子车", "亓官", "司寇", "巫马", "公西", "颛孙", "壤驷", "公良"
)

# 女生单字与精选双字名库
GIRL_SINGLE_CHARS = "".join(dict.fromkeys(
    "秀娟英华慧巧美娜静淑惠珠翠雅芝玉萍红娥玲芬芳燕彩春菊兰凤洁梅琳素云莲真环雪荣"
    "爱妹霞香月莺媛艳瑞凡佳嘉琼勤珍贞莉桂娣叶璧璐娅琦晶妍茜秋珊莎锦黛青倩婷姣婉娴瑾"
    "颖露瑶怡婵雁蓓纨仪荷丹蓉眉君琴蕊薇菁梦岚苑婕馨瑗琰韵融园艺咏卿聪澜纯毓悦昭冰爽"
    "琬茗羽希宁欣飘育滢馥筠柔竹霭凝晓欢霄枫芸菲寒伊亚宜可姬舒影荔枝思丽"
    "梓涵诗雨楚汐语嫣若曦清书瑜知夏曼殊芷诺慕晴星桐念慈微安然初南絮画屏浅吟落疏流半汀瓷紫采歌河"
    "汐玥昕彤洛熙沁沐晚意曼馨琪婷萱玥婧淑钰漫妮嫦芙依娜沛菡傲菱惜新海夜柏水醉蓝从又碧元怜妙易烟如寻向灵映孤笑"
))
GIRL_DOUBLE_NAMES = (
    "梓涵", "诗涵", "欣怡", "芸汐", "雨桐", "语嫣", "若曦", "清妍", "书瑶", "瑾瑜",
    "知夏", "芷若", "依诺", "婉清", "慕晴", "语桐", "微澜", "安然", "初夏", "清欢",
    "半夏", "汀兰", "采薇", "清歌", "沁雪", "沐晴", "知意", "昭华", "语汐", "可馨",
    "诗琪", "雨婷", "佳琪", "梦洁", "雅静", "韵寒", "莉姿", "沛玲", "欣妍", "曼玉",
    "欢馨", "优璇", "雨嘉", "娅楠", "明美", "惠茜", "漫妮", "香茹", "月婵", "嫦曦",
    "静香", "梦璐", "凌薇", "美莲", "雅芙", "雪丽", "依娜", "雅琳", "曼婷", "雪涵",
    "淑颖", "钰彤", "婧琪", "彤萱", "玥婷", "敏媛", "梦琪", "忆柳", "之桃", "慕青",
    "问兰", "尔岚", "元香", "疏影", "沛菡", "傲珊", "曼文", "乐菱", "星竹", "南絮",
    "惜文", "香寒", "新柔", "语蓉", "海安", "夜蓉", "涵柏", "水桃", "醉蓝", "清秋",
    "语琴", "从彤", "傲晴", "语兰", "又菱", "碧彤", "元霜", "怜梦", "紫寒", "妙彤",
    "曼易", "南莲", "紫翠", "雨寒", "易烟", "如萱", "若南", "寻真", "晓亦", "向珊",
    "慕灵", "以蕊", "寻雁", "映易", "雪柳", "素锦", "笑霜", "海云", "凝天", "沛珊"
)

# 男生单字与精选双字名库
BOY_SINGLE_CHARS = "".join(dict.fromkeys(
    "伟刚勇毅俊峰强军平保东文辉力明永健世广志义兴良海山仁波宁贵福生龙元全国胜学祥才发武新利清飞彬富顺信子杰涛昌成康"
    "星光天达安岩中茂进林有坚和彪博诚先敬震振壮会思群豪心邦承乐绍功松善厚庆磊民友裕河哲江超浩亮政谦亨奇固之轮翰朗伯"
    "宏言若鸣朋斌梁栋维启克伦翔旭鹏泽晨辰士以建家致树炎德行时泰盛雄琛钧冠策腾楠榕风航弘"
    "宇轩梓远源佑瑞霖然墨皓铭奕景云舟沐阳铄修知君凌翊坤瑾瑜圣楷晋洋鑫煊昊宸骞鹤越靖高格瀚涵煦"
    "烨苑黎昕尧鸿祺荣智嘉煜懿渊正立峻晟翊凯耀潇驰修洁钦秉叙白蹊川昭廷少游仲谋季叔非微"
))
BOY_DOUBLE_NAMES = (
    "浩宇", "子轩", "梓豪", "宇轩", "俊杰", "致远", "思源", "文博", "天佑", "明轩",
    "瑞霖", "浩然", "子墨", "宇航", "皓轩", "铭泽", "奕辰", "景行", "云舟", "沐阳",
    "景铄", "修远", "知行", "君浩", "凌云", "瑾瑜", "圣杰", "楷瑞", "建辉", "晋鹏",
    "天磊", "绍辉", "泽洋", "鑫磊", "鹏煊", "昊强", "伟宸", "博超", "君昊", "子骞",
    "鹏涛", "炎彬", "鹤轩", "越彬", "风华", "靖琪", "明诚", "瀚文", "弘文", "哲瀚",
    "雨泽", "烨伟", "苑杰", "黎昕", "远航", "旭尧", "鸿涛", "伟祺", "荣轩", "越泽",
    "智宸", "嘉懿", "煜城", "懿轩", "烨华", "煜祺", "智渊", "正豪", "昊然", "明杰",
    "立诚", "立轩", "立辉", "峻熙", "嘉熙", "晟睿", "天翊", "凯瑞", "健雄", "耀杰",
    "潇然", "子涵", "星河", "钰轩", "智辉", "俊驰", "烨磊", "文昊", "修洁", "高格",
    "光华", "国源", "宇泽", "涵亮", "涵煦", "翊坤", "仲谋", "伯言", "季常", "叔平",
    "浩瀚", "景澄", "怀瑾", "钦文", "清源", "承泽", "秉文", "叙白", "言蹊", "泽川",
    "昭明", "敬尧", "廷玉", "少游", "知非", "见微", "云帆", "长风", "济沧", "星野"
)


_YOUNG_JOBS, _YOUNG_WEIGHTS = zip(*YOUNG_OCCUPATIONS)
_ADULT_JOBS, _ADULT_WEIGHTS = zip(*ADULT_OCCUPATIONS)
_SENIOR_JOBS, _SENIOR_WEIGHTS = zip(*SENIOR_OCCUPATIONS)


EDUCATION_LEVELS = ("初中及以下", "高中/中专", "大专", "本科", "硕士及以上")
STRICT_DEGREE_OCCUPATIONS = frozenset({
    "软件工程师", "律师", "中小学教师", "医护人员", "基层公务员", "银行柜员"
})
WHITE_COLLAR_OCCUPATIONS = frozenset({
    "公司职员", "会计", "出纳", "行政专员", "文员", "采购员", "外贸业务员",
    "电商运营", "平面设计", "部门经理", "保险顾问", "房产中介"
})
BLUE_COLLAR_OCCUPATIONS = frozenset({
    "工厂普工", "保安", "保洁员", "务农人员", "装修工人", "水电维修工",
    "电工", "厨师", "货车司机", "外卖骑手", "快递员", "餐饮店员", "超市收银员"
})


def get_job(age: int = None) -> str:
    """按年龄段与现实分布生成随机职业"""
    if age is not None and age >= 60:
        return random.choices(_SENIOR_JOBS, weights=_SENIOR_WEIGHTS, k=1)[0]
    if age is not None and age < 25:
        return random.choices(_YOUNG_JOBS, weights=_YOUNG_WEIGHTS, k=1)[0]
    return random.choices(_ADULT_JOBS, weights=_ADULT_WEIGHTS, k=1)[0]


def get_education(age: int = None, occupation: str = None) -> str:
    """按年龄段与职业门槛生成符合现实分布的学历"""
    if age is not None and age >= 60:
        weights = [64.0, 24.0, 7.0, 4.5, 0.5]
    elif age is not None and age < 25:
        weights = [6.0, 20.0, 32.0, 39.0, 3.0 if age >= 22 else 0.0]
    else:
        weights = [28.0, 28.0, 22.0, 19.0, 3.0]

    if occupation in STRICT_DEGREE_OCCUPATIONS:
        weights = [0.0, 3.0, 22.0, 63.0, 12.0 if (age is None or age >= 22) else 0.0]
    elif occupation in WHITE_COLLAR_OCCUPATIONS:
        multipliers = (0.25, 0.85, 1.4, 1.5, 1.2)
        weights = [w * m for w, m in zip(weights, multipliers)]
    elif occupation in BLUE_COLLAR_OCCUPATIONS:
        multipliers = (1.5, 1.4, 0.7, 0.3, 0.0)
        weights = [w * m for w, m in zip(weights, multipliers)]

    return random.choices(EDUCATION_LEVELS, weights=weights, k=1)[0]


def get_gender() -> str:
    """按中国现实人口性别比（约 51.2% 男 / 48.8% 女）生成随机性别 ('M' 或 'F')"""
    return "M" if random.random() < 0.512 else "F"

# 浙江省现行区县行政区划代码（已移除撤销的江干区、下城区、江东区，补充临平区、钱塘区）
ZHEJIANG_AREA_CODES = {
    '杭州市': {
        '上城区': '330102',
        '拱墅区': '330105',
        '西湖区': '330106',
        '滨江区': '330108',
        '萧山区': '330109',
        '余杭区': '330110',
        '富阳区': '330111',
        '临安区': '330112',
        '临平区': '330113',
        '钱塘区': '330114',
        '桐庐县': '330122',
        '淳安县': '330127',
        '建德市': '330182'
    },
    '宁波市': {
        '海曙区': '330203',
        '江北区': '330205',
        '北仑区': '330206',
        '镇海区': '330211',
        '鄞州区': '330212',
        '奉化区': '330213',
        '象山县': '330225',
        '宁海县': '330226',
        '余姚市': '330281',
        '慈溪市': '330282'
    },
    '温州市': {
        '鹿城区': '330302',
        '龙湾区': '330303',
        '瓯海区': '330304',
        '洞头区': '330305',
        '永嘉县': '330324',
        '平阳县': '330326',
        '苍南县': '330327',
        '文成县': '330328',
        '泰顺县': '330329',
        '瑞安市': '330381',
        '乐清市': '330382'
    },
    '嘉兴市': {
        '南湖区': '330402',
        '秀洲区': '330411',
        '嘉善县': '330421',
        '海盐县': '330424',
        '海宁市': '330481',
        '平湖市': '330482',
        '桐乡市': '330483'
    },
    '湖州市': {
        '吴兴区': '330502',
        '南浔区': '330503',
        '德清县': '330521',
        '长兴县': '330522',
        '安吉县': '330523'
    },
    '绍兴市': {
        '越城区': '330602',
        '柯桥区': '330603',
        '上虞区': '330604',
        '新昌县': '330624',
        '诸暨市': '330681',
        '嵊州市': '330683'
    },
    '金华市': {
        '婺城区': '330702',
        '金东区': '330703',
        '武义县': '330723',
        '浦江县': '330726',
        '磐安县': '330727',
        '兰溪市': '330781',
        '义乌市': '330782',
        '东阳市': '330783',
        '永康市': '330784'
    },
    '衢州市': {
        '柯城区': '330802',
        '衢江区': '330803',
        '常山县': '330822',
        '开化县': '330824',
        '龙游县': '330825',
        '江山市': '330881'
    },
    '舟山市': {
        '定海区': '330902',
        '普陀区': '330903',
        '岱山县': '330921',
        '嵊泗县': '330922'
    },
    '台州市': {
        '椒江区': '331002',
        '黄岩区': '331003',
        '路桥区': '331004',
        '玉环市': '331021',
        '三门县': '331022',
        '天台县': '331023',
        '仙居县': '331024',
        '温岭市': '331081',
        '临海市': '331082'
    },
    '丽水市': {
        '莲都区': '331102',
        '青田县': '331121',
        '缙云县': '331122',
        '遂昌县': '331123',
        '松阳县': '331124',
        '云和县': '331125',
        '庆元县': '331126',
        '景宁畲族自治县': '331127',
        '龙泉市': '331181'
    }
}

ZHEJIANG_OTHER_CITIES = [city for city in ZHEJIANG_AREA_CODES if city != '温州市']

# 浙江省地市主邮编与常见区县邮编映射
ZHEJIANG_CITY_POSTCODES = {
    '杭州市': '310000',
    '宁波市': '315000',
    '温州市': '325000',
    '嘉兴市': '314000',
    '湖州市': '313000',
    '绍兴市': '312000',
    '金华市': '321000',
    '衢州市': '324000',
    '舟山市': '316000',
    '台州市': '317000',
    '丽水市': '323000',
}

ZHEJIANG_DISTRICT_POSTCODES = {
    '330109': '311200', '330110': '311100', '330111': '311400',
    '330206': '315800', '330281': '315400', '330282': '315300',
    '330324': '325100', '330381': '325200', '330382': '325600',
    '330421': '314100', '330481': '314400', '330483': '314500',
    '330521': '313200', '330522': '313100', '330523': '313300',
    '330604': '312300', '330681': '311800', '330683': '312400',
    '330782': '322000', '330783': '322100', '330784': '321300',
    '330822': '324200', '330825': '324400', '330881': '324100',
    '330903': '316100', '330921': '316200',
    '331021': '317600', '331081': '317500', '331082': '317000',
    '331121': '323900', '331122': '321400', '331181': '323700',
}

# 全国（非浙江）代表性区县级行政区划与对应邮编：(前6位区划代码, 完整区划名, 6位邮编)
NON_ZHEJIANG_AREAS = (
    ('110101', '北京市东城区', '100010'),
    ('120101', '天津市和平区', '300041'),
    ('130102', '河北省石家庄市长安区', '050011'),
    ('140105', '山西省太原市小店区', '030032'),
    ('150102', '内蒙古自治区呼和浩特市新城区', '010010'),
    ('210102', '辽宁省沈阳市和平区', '110001'),
    ('220102', '吉林省长春市南关区', '130022'),
    ('230102', '黑龙江省哈尔滨市道里区', '150010'),
    ('310101', '上海市黄浦区', '200001'),
    ('320102', '江苏省南京市玄武区', '210018'),
    ('340102', '安徽省合肥市瑶海区', '230011'),
    ('350102', '福建省福州市鼓楼区', '350001'),
    ('360102', '江西省南昌市东湖区', '330006'),
    ('370102', '山东省济南市历下区', '250014'),
    ('410102', '河南省郑州市中原区', '450007'),
    ('420102', '湖北省武汉市江岸区', '430014'),
    ('430102', '湖南省长沙市芙蓉区', '410011'),
    ('440106', '广东省广州市天河区', '510630'),
    ('450102', '广西壮族自治区南宁市兴宁区', '530012'),
    ('460105', '海南省海口市秀英区', '570311'),
    ('500103', '重庆市渝中区', '400010'),
    ('510104', '四川省成都市锦江区', '610016'),
    ('520102', '贵州省贵阳市南明区', '550002'),
    ('530102', '云南省昆明市五华区', '650021'),
    ('540102', '西藏自治区拉萨市城关区', '850000'),
    ('610102', '陕西省西安市新城区', '710004'),
    ('620102', '甘肃省兰州市城关区', '730030'),
    ('630102', '青海省西宁市城东区', '810007'),
    ('640104', '宁夏回族自治区银川市兴庆区', '750001'),
    ('650102', '新疆维吾尔自治区乌鲁木齐市天山区', '830002'),
)

ID_CARD_FACTORS = (7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2)
ID_CARD_CHECK_CODES = ('1', '0', 'X', '9', '8', '7', '6', '5', '4', '3', '2')


# 获取浙江省所有区县的地区代码，可以替换身份证前6位
def _generate_random_zhejiang_area(city_name: str = None):
    if city_name is None:
        # 设置温州市的概率为80%，其他城市合计的概率为20%
        city_name = '温州市' if random.random() < 0.8 else random.choice(ZHEJIANG_OTHER_CITIES)
    districts = ZHEJIANG_AREA_CODES[city_name]
    district = random.choice(tuple(districts.keys()))
    area_code = districts[district]
    zip_code = ZHEJIANG_DISTRICT_POSTCODES.get(area_code, ZHEJIANG_CITY_POSTCODES[city_name])

    return area_code, f"浙江省{city_name}{district}", zip_code


def _pick_area(zj_ratio: float = DEFAULT_ZHEJIANG_RATIO):
    """按浙江比例随机选择一个真实区县，返回 (area_code, region, zip_code)。"""
    if random.random() < zj_ratio:
        return _generate_random_zhejiang_area()
    return random.choice(NON_ZHEJIANG_AREAS)


def _pick_current_area(hukou_region: str, hukou_zip_code: str, zj_ratio: float = DEFAULT_ZHEJIANG_RATIO, same_city_ratio: float = 0.8):
    """根据户籍地生成现住址所属区县及邮编（默认 80% 同城，20% 跨市/跨省流动）。"""
    if random.random() < same_city_ratio:
        if hukou_region.startswith("浙江省"):
            for city_name in ZHEJIANG_AREA_CODES:
                if hukou_region.startswith(f"浙江省{city_name}"):
                    _, current_region, current_zip = _generate_random_zhejiang_area(city_name=city_name)
                    return current_region, current_zip
        return hukou_region, hukou_zip_code

    for _ in range(5):
        _, current_region, current_zip = _pick_area(zj_ratio)
        if current_region != hukou_region:
            return current_region, current_zip
    return current_region, current_zip


def get_name(option: int = 1):
    """生成随机姓名。option=1 返回姓名，2 返回 (姓名, 性别)，3 返回 (姓名, 性别, 身份证)。"""
    if option not in (1, 2, 3):
        raise ValueError("option must be 1, 2, or 3")

    # 姓氏选取：约 2% 概率使用复姓，约 70% 概率从前100个全国高频大姓中选取，约 28% 概率从全部单姓字典中选取
    r_surname = random.random()
    if r_surname < 0.02:
        surname = random.choice(COMPOUND_SURNAMES)
    elif r_surname < 0.72:
        surname = random.choice(SURNAMES[:100])
    else:
        surname = random.choice(SURNAMES)

    name_sex = get_gender()
    r_mode = random.random()
    single_pool = BOY_SINGLE_CHARS if name_sex == 'M' else GIRL_SINGLE_CHARS
    double_pool = BOY_DOUBLE_NAMES if name_sex == 'M' else GIRL_DOUBLE_NAMES

    # 名字生成策略：15% 单字名，40% 精选双字名，45% 独立双字组合
    if r_mode < 0.15:
        given_name = random.choice(single_pool)
    elif r_mode < 0.55:
        given_name = random.choice(double_pool)
    else:
        c1, c2 = random.sample(single_pool, 2)
        given_name = c1 + c2

    full_name = surname + given_name
    if option == 1:
        return full_name
    if option == 2:
        return full_name, name_sex
    id_card, _ = random_id_card(gender=name_sex)
    return full_name, name_sex, id_card


def get_random_time() -> str:
    """生成当天 08:30:00 至 17:00:00 之间的随机时间字符串"""
    start_time = datetime.time(8, 30)
    end_time = datetime.time(17, 0)
    current_date = datetime.datetime.now().date()
    start_datetime = datetime.datetime.combine(current_date, start_time)
    end_datetime = datetime.datetime.combine(current_date, end_time)

    offset_seconds = random.randint(0, int((end_datetime - start_datetime).total_seconds()))
    random_time = start_datetime + datetime.timedelta(seconds=offset_seconds)
    return random_time.strftime("%Y-%m-%d %H:%M:%S")


def calc_luhn_check_digit(number_without_check: str) -> str:
    """根据 Luhn（模 10）算法计算最后一位校验码"""
    total = 0
    for idx, ch in enumerate(reversed(number_without_check)):
        digit = int(ch)
        if idx % 2 == 0:
            digit *= 2
            if digit > 9:
                digit -= 9
        total += digit
    return str((10 - (total % 10)) % 10)


MOBILE_PREFIXES = (
    "130", "131", "132", "133", "134", "135", "136", "137", "138", "139",
    "150", "151", "152", "153", "155", "156", "157", "158", "159",
    "176", "177", "178",
    "180", "181", "182", "183", "184", "185", "186", "187", "188", "189",
    "198", "199",
)
EMAIL_DOMAINS = ("qq.com", "163.com", "126.com", "foxmail.com", "gmail.com", "outlook.com")
EMAIL_CHARS = "abcdefghijklmnopqrstuvwxyz0123456789"


def get_mobile_number() -> str:
    """生成 11 位中国大陆常见号段手机号码"""
    return random.choice(MOBILE_PREFIXES) + f"{random.randint(0, 99999999):08d}"


def get_credit_card() -> str:
    """生成 16 位且通过 Luhn 校验的信用卡号"""
    prefix = random.choice(("4", "51", "52", "53", "54", "55", "62"))
    body = "".join(random.choices("0123456789", k=15 - len(prefix)))
    card15 = prefix + body
    return card15 + calc_luhn_check_digit(card15)


def get_email() -> str:
    """生成常见免费邮箱地址"""
    length = random.randint(6, 11)
    user = random.choice(EMAIL_CHARS[:26]) + "".join(random.choices(EMAIL_CHARS, k=length - 1))
    return f"{user}@{random.choice(EMAIL_DOMAINS)}"


def get_ipv4() -> str:
    """生成随机公网 IPv4 地址"""
    while True:
        a = random.randint(1, 223)
        if a in (10, 127):
            continue
        b = random.randint(0, 255)
        if (a == 172 and 16 <= b <= 31) or (a == 192 and b == 168):
            continue
        return f"{a}.{b}.{random.randint(0, 255)}.{random.randint(1, 254)}"


def _random_birth_date(min_age: int = 20, max_age: int = 70) -> str:
    """生成指定年龄范围内的随机出生日期 (YYYYMMDD)"""
    today = datetime.date.today()
    safe_day = 28 if (today.month == 2 and today.day == 29) else today.day
    start_date = datetime.date(today.year - max_age, today.month, safe_day)
    end_date = datetime.date(today.year - min_age, today.month, safe_day)
    delta_days = (end_date - start_date).days
    return (start_date + datetime.timedelta(days=random.randint(0, delta_days))).strftime('%Y%m%d')


def get_bank_card() -> str:
    """生成 19 位使用主流银行真实 BIN 前缀且通过 Luhn 校验的借记卡号"""
    bin_prefix = random.choice(BANK_CARD_BINS)
    prefix18 = bin_prefix + "".join(random.choices("0123456789", k=12))
    return prefix18 + calc_luhn_check_digit(prefix18)


def get_married(age: int = None, gender: str = None) -> str:
    """按年龄与法定婚龄生成符合现实分布的婚姻状况"""
    if age is None:
        return random.choices(MARITAL_STATUSES, weights=(65, 28, 5, 2), k=1)[0]

    legal_age = 22 if gender == "M" else 20
    if age < legal_age:
        return "未婚"
    if age < 25:
        return random.choices(MARITAL_STATUSES, weights=(14, 85, 1, 0), k=1)[0]
    if age < 35:
        return random.choices(MARITAL_STATUSES, weights=(58, 38, 4, 0), k=1)[0]
    if age < 60:
        return random.choices(MARITAL_STATUSES, weights=(84, 8, 7, 1), k=1)[0]
    return random.choices(MARITAL_STATUSES, weights=(78, 2, 5, 15), k=1)[0]

# 汇总所有信息
def calc_id_card_checksum(id17: str) -> str:
    """根据国家标准 GB 11643-1999 计算身份证第18位校验码"""
    s = sum(int(id17[i]) * ID_CARD_FACTORS[i] for i in range(17))
    return ID_CARD_CHECK_CODES[s % 11]


def _random_id_card_with_region(gender=None, zj_ratio=0.9):
    """
    生成合规的18位身份证号码。
    :param gender: 'M' 为男(第17位奇数)，'F' 为女(第17位偶数)，None 为随机
    :param zj_ratio: 归属地在浙江的概率，默认 0.9 (90%浙江，10%全国)
    :return: (id_card, area_code, region, zip_code) 身份证、前6位地区代码、行政区名称和邮政编码
    """
    if isinstance(zj_ratio, bool) or not isinstance(zj_ratio, (int, float)) or not 0 <= zj_ratio <= 1:
        raise ValueError("zj_ratio must be a number between 0 and 1")

    normalized_gender = gender.strip().upper() if isinstance(gender, str) else gender
    if normalized_gender in {'M', 'MALE', '男'}:
        gender = 'M'
    elif normalized_gender in {'F', 'FEMALE', '女'}:
        gender = 'F'
    else:
        gender = None

    area_code, region, zip_code = _pick_area(zj_ratio)

    birth_date = _random_birth_date(min_age=20, max_age=70)
    if gender == 'M':
        order = random.randrange(1, 1000, 2)
    elif gender == 'F':
        order = random.randrange(2, 1000, 2)
    else:
        order = random.randint(1, 999)
    sequence = f'{order:03d}'
    id17 = f'{area_code}{birth_date}{sequence}'
    return id17 + calc_id_card_checksum(id17), area_code, region, zip_code


def random_id_card(gender=None, zj_ratio=0.9):
    """生成身份证号码及其前6位地区代码。"""
    id_card, area_code, _, _ = _random_id_card_with_region(gender, zj_ratio)
    return id_card, area_code


HUKOU_STREETS = (
    "城东街道", "城南街道", "城西街道", "城北街道", "新安街道",
    "永安街道", "和平街道", "文昌街道", "锦绣街道", "南门街道",
    "北关街道", "中山街道", "解放街道", "建设街道", "新华街道",
    "光明街道", "朝阳街道", "凤山街道", "城关街道", "青云街道",
)
HUKOU_TOWNS = (
    "新安镇", "永安镇", "和平镇", "文昌镇", "锦绣镇",
    "东山镇", "西溪镇", "南浦镇", "北港镇", "清河镇",
    "柳河镇", "凤鸣镇", "青山镇", "清溪镇", "双桥镇",
    "安平镇", "石桥镇", "兴隆镇", "太平镇", "松林镇",
)
HUKOU_VILLAGES = (
    "向阳村", "红旗村", "幸福村", "建新村", "朝阳村",
    "东风村", "前进村", "胜利村", "团结村", "丰收村",
    "和平村", "光明村", "新华村", "长青村", "金山村",
    "银水村", "青山村", "绿柳村", "杏花村", "桃源村",
)
ROADS = (
    "人民路", "解放路", "中山路", "建设路", "光明路",
    "文化路", "振兴路", "和平路", "新华路", "朝阳路",
    "锦绣路", "迎宾路", "学院路", "育才路", "幸福路",
    "江南大道", "滨江路", "环城路", "车站大道", "府前街",
)
RESIDENTIAL_COMPOUNDS = (
    "锦绣花园", "阳光名苑", "碧水华庭", "康乐新村", "幸福家园",
    "翠微小区", "文昌雅苑", "春晖公寓", "紫荆苑", "江南名府",
    "金域华府", "盛世嘉园", "桂花苑", "书香门第", "御景园",
    "宏泰小区", "丽景花苑", "嘉和苑", "怡景园", "梧桐苑",
)
DORMITORIES_AND_APARTMENTS = (
    "工业园员工宿舍", "高新园区宿舍楼", "青年公寓", "人才公寓",
    "创业大厦", "时代广场公寓", "蓝领公寓", "经开区职工宿舍",
)
URBAN_VILLAGE_LANES = (
    "新村巷", "东街", "西街", "南巷", "北街", "老街", "横街", "后巷",
)

ZHEJIANG_PLATE_PREFIXES = {
    '杭州市': '浙A', '宁波市': '浙B', '温州市': '浙C', '绍兴市': '浙D',
    '湖州市': '浙E', '嘉兴市': '浙F', '金华市': '浙G', '衢州市': '浙H',
    '台州市': '浙J', '丽水市': '浙K', '舟山市': '浙L',
}
NON_ZHEJIANG_PLATE_PREFIXES = (
    ('北京市', ('京A', '京C', '京E', '京F', '京H', '京N', '京Q')),
    ('天津市', ('津A', '津B', '津C')),
    ('河北省石家庄市', ('冀A',)),
    ('山西省太原市', ('晋A',)),
    ('内蒙古自治区呼和浩特市', ('蒙A',)),
    ('辽宁省沈阳市', ('辽A',)),
    ('吉林省长春市', ('吉A',)),
    ('黑龙江省哈尔滨市', ('黑A',)),
    ('上海市', ('沪A', '沪B', '沪D', '沪E')),
    ('江苏省南京市', ('苏A',)),
    ('安徽省合肥市', ('皖A',)),
    ('福建省福州市', ('闽A',)),
    ('江西省南昌市', ('赣A',)),
    ('山东省济南市', ('鲁A',)),
    ('河南省郑州市', ('豫A',)),
    ('湖北省武汉市', ('鄂A',)),
    ('湖南省长沙市', ('湘A',)),
    ('广东省广州市', ('粤A',)),
    ('广西壮族自治区南宁市', ('桂A',)),
    ('海南省海口市', ('琼A',)),
    ('重庆市', ('渝A', '渝B', '渝D')),
    ('四川省成都市', ('川A',)),
    ('贵州省贵阳市', ('贵A',)),
    ('云南省昆明市', ('云A',)),
    ('西藏自治区拉萨市', ('藏A',)),
    ('陕西省西安市', ('陕A',)),
    ('甘肃省兰州市', ('甘A',)),
    ('青海省西宁市', ('青A',)),
    ('宁夏回族自治区银川市', ('宁A',)),
    ('新疆维吾尔自治区乌鲁木齐市', ('新A',)),
)
# 民用号牌禁用字母 I 和 O
PLATE_LETTERS = "ABCDEFGHJKLMNPQRSTUVWXYZ"
PLATE_DIGITS = "0123456789"


def _random_room_number() -> str:
    """生成贴近实际的楼层房号（如 302、1501）"""
    floor = random.randint(1, 24)
    door = random.randint(1, 4)
    return f"{floor}{door:02d}"


def _resolve_plate_prefix(region: str) -> str:
    """根据行政区划解析对应的真实车牌发牌机关代号。"""
    if region.startswith("浙江省"):
        for city_name, prefix in ZHEJIANG_PLATE_PREFIXES.items():
            if region.startswith(f"浙江省{city_name}"):
                return prefix
    for prefix_region, prefixes in NON_ZHEJIANG_PLATE_PREFIXES:
        if region.startswith(prefix_region):
            return random.choice(prefixes)
    return random.choice(tuple(ZHEJIANG_PLATE_PREFIXES.values()))


def generate_license_plate(current_region: str, zj_ratio: float = DEFAULT_ZHEJIANG_RATIO) -> str:
    """生成符合 GA 36-2018 规则、且 85% 与现住址同城的真实车牌号（含蓝牌与新能源绿牌）。"""
    if random.random() < 0.85:
        prefix = _resolve_plate_prefix(current_region)
    else:
        _, other_region, _ = _pick_area(zj_ratio)
        prefix = _resolve_plate_prefix(other_region)

    # 约 20% 概率为 8 位小型新能源汽车绿牌（D 纯电 / F 混动）
    if random.random() < 0.2:
        energy_type = random.choice(("D", "F"))
        if random.random() < 0.7:
            suffix = "".join(random.choices(PLATE_DIGITS, k=5))
        else:
            suffix = random.choice(PLATE_LETTERS) + "".join(random.choices(PLATE_DIGITS, k=4))
        return f"{prefix}{energy_type}{suffix}"

    # 普通小型汽车蓝牌（5 位字母+数字混编，避免全纯数字）
    pattern = random.choice((
        "LDDDD", "DLDDD", "DDLDD", "LLDDD", "LDDDL", "DLDLD"
    ))
    body = "".join(
        random.choice(PLATE_LETTERS if ch == "L" else PLATE_DIGITS)
        for ch in pattern
    )
    return f"{prefix}{body}"


def generate_residential_address(region: str) -> str:
    """生成涵盖小区、老街巷/城中村、镇村自建房、公寓宿舍、临街住宅的多样化现住址。"""
    road = random.choice(ROADS)
    room = _random_room_number()
    is_district = region.endswith("区")
    rural_weight = 0.10 if is_district else 0.35

    r = random.random()
    # 1. 镇村自建房
    if r < rural_weight:
        town = random.choice(HUKOU_TOWNS)
        village = random.choice(HUKOU_VILLAGES)
        if random.random() < 0.5:
            return f"{region}{town}{village}{random.randint(1, 15)}组{random.randint(1, 299)}号"
        return f"{region}{town}{village}{random.randint(1, 299)}号"

    # 剩余比例在城市/城镇多种居住形态间分配
    urban_r = (r - rural_weight) / (1.0 - rural_weight)
    # 2. 普通商品房小区（约占城镇住户 55%）
    if urban_r < 0.55:
        compound = random.choice(RESIDENTIAL_COMPOUNDS)
        if random.random() < 0.7:
            return (
                f"{region}{road}{random.randint(1, 499)}号"
                f"{compound}{random.randint(1, 20)}幢{random.randint(1, 4)}单元{room}室"
            )
        return f"{region}{compound}{random.randint(1, 25)}栋{room}室"

    # 3. 老式街巷 / 城中村出租屋（约占城镇住户 22%）
    if urban_r < 0.77:
        if random.random() < 0.5:
            return f"{region}{road}{random.randint(1, 300)}弄{random.randint(1, 50)}号{room}室"
        street = random.choice(HUKOU_STREETS)
        lane = random.choice(URBAN_VILLAGE_LANES)
        return f"{region}{street}{lane}{random.randint(1, 180)}号{random.randint(2, 6)}0{random.randint(1, 4)}室"

    # 4. 单身公寓 / 员工宿舍（约占城镇住户 15%）
    if urban_r < 0.92:
        apt = random.choice(DORMITORIES_AND_APARTMENTS)
        if "宿舍" in apt:
            return f"{region}{road}{random.randint(1, 299)}号{apt}{random.randint(1, 6)}号楼{random.randint(2, 6)}0{random.randint(1, 8)}室"
        return f"{region}{road}{random.randint(1, 299)}号{apt}{room}室"

    # 5. 临街商铺/自住门面（约占城镇住户 8%）
    if random.random() < 0.5:
        return f"{region}{road}{random.randint(1, 399)}号"
    return f"{region}{road}{random.randint(1, 399)}号{random.randint(2, 4)}楼"


def generate_hukou_address(region: str) -> str:
    """生成行政区划与身份证归属地一致的户籍地址。"""
    urban_prob = 0.85 if region.endswith("区") else 0.45
    if random.random() < urban_prob:
        street = random.choice(HUKOU_STREETS)
        road = random.choice(ROADS)
        if random.random() < 0.65:
            compound = random.choice(RESIDENTIAL_COMPOUNDS)
            return (
                f"{region}{street}{road}{random.randint(1, 499)}号"
                f"{compound}{random.randint(1, 20)}幢{_random_room_number()}室"
            )
        return f"{region}{street}{road}{random.randint(1, 499)}号"

    town = random.choice(HUKOU_TOWNS)
    village = random.choice(HUKOU_VILLAGES)
    if random.random() < 0.5:
        return f"{region}{town}{village}{random.randint(1, 15)}组{random.randint(1, 299)}号"
    return f"{region}{town}{village}{random.randint(1, 299)}号"


def generate_person_record(zj_ratio: float = DEFAULT_ZHEJIANG_RATIO) -> list:
    """生成单条完整人员信息记录"""
    name, name_sex = get_name(2)
    # 保证身份证的性别码（第17位）与姓名性别一致，并应用地区比例
    id_card, _, hukou_region, hukou_zip_code = _random_id_card_with_region(
        gender=name_sex, zj_ratio=zj_ratio
    )
    birth_year = int(id_card[6:10])
    age = datetime.datetime.now().year - birth_year

    current_region, current_zip_code = _pick_current_area(
        hukou_region=hukou_region,
        hukou_zip_code=hukou_zip_code,
        zj_ratio=zj_ratio,
    )

    gender_label = "男" if name_sex == "M" else "女"
    occupation = get_job(age=age)
    education = get_education(age=age, occupation=occupation)

    return [
        name,
        gender_label,
        id_card,
        education,
        occupation,
        get_married(age=age, gender=name_sex),
        current_zip_code,
        generate_residential_address(current_region),
        generate_hukou_address(hukou_region),
        generate_license_plate(current_region, zj_ratio=zj_ratio),
        get_mobile_number(),
        get_bank_card(),
        get_credit_card(),
        get_email(),
        get_ipv4(),
        get_random_time(),
    ]


def main(num_records: int = DEFAULT_NUM_RECORDS, zj_ratio: float = DEFAULT_ZHEJIANG_RATIO) -> None:
    """批量生成测试数据并追加写入项目根目录的 data.xlsx"""
    base_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    file_path = os.path.join(base_dir, 'data.xlsx')

    print(
        f"正在生成 {num_records} 条数据"
        f"（身份证地址配置：{round(zj_ratio * 100)}% 浙江，{round((1 - zj_ratio) * 100)}% 全国）..."
    )
    rows = [generate_person_record(zj_ratio=zj_ratio) for _ in range(num_records)]

    if os.path.isfile(file_path):
        wb = openpyxl.load_workbook(file_path)
        ws = wb.active
        if ws.max_row == 0:
            ws.append(list(COLUMNS))
        else:
            existing_header = [cell.value for cell in ws[1]]
            if existing_header != list(COLUMNS):
                raise ValueError(
                    f"现有文件 {file_path} 的表头与当前模板不一致，请先备份或删除旧文件后再运行。"
                )
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(list(COLUMNS))

    for row in rows:
        ws.append(row)

    wb.save(file_path)
    print(f"数据已成功写入: {file_path}")


if __name__ == '__main__':
    main()
