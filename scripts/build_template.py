#!/usr/bin/env python3
"""生成填报模板 templates/kctb_填报模板.xlsx。

python3 scripts/build_template.py
"""
import csv, os
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DICTS = os.path.join(ROOT, 'dicts')
OUT = os.path.join(ROOT, 'templates', 'kctb_填报模板.xlsx')

HDR = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
SUB_FILL = PatternFill('solid', fgColor='DDEBF7')
EX_FILL = PatternFill('solid', fgColor='FFF2CC')
EX_FONT = Font(color='7F6000', italic=True, size=10)
NOTE_FONT = Font(color='808080', size=9)
THIN = Side(style='thin', color='BFBFBF')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def load(name):
    with open(os.path.join(DICTS, name), encoding='utf-8-sig') as f:
        return list(csv.reader(f))


def col(header, field, width=14, req=False, dv=None, note=None):
    return {'header': header, 'field': field, 'width': width, 'req': req, 'dv': dv, 'note': note}


wb = Workbook()
wb.remove(wb.active)

COLS = {}

COLS['附表1'] = [
    col('序号', 'seq', 6, note='模板用，不导入'),
    col('项目名称', 'xmname', 36, req=True, note='同一项目的多行必须名称完全一致；系统会校验重名'),
    col('项目类别', 'xmcate', 10), col('省份', 'sssf', 12, req=True), col('市州', 'ssds', 12, req=True),
    col('县区', 'ssxq', 12), col('负责人姓名', 'fzrxm', 12), col('负责人手机', 'fzrdh', 14),
    col('中央财政(万元)', 'zycz', 14), col('地方财政(万元)', 'dfcz', 14), col('社会资金(万元)', 'shzj', 14),
    col('资金指向大类', 'zjzxdl', 18, req=True), col('资金指向小类', 'zjzxxl', 20, req=True),
    col('资金指向比例尺', 'zjzxblc', 16, req=True, note='比例尺必须属于所选小类'),
    col('工作类别码', 'gzxlcode', 12, req=True, note='0101…1009，见「列映射」'),
    col('本年完成图幅数', 'bnwctfs', 12), col('本年完成面积(k㎡)', 'bnwcmj', 14),
    col('本年实施图幅数', 'bnsstfs', 12), col('本年实施面积(k㎡)', 'bnssmj', 14),
    col('项目图幅号', 'xmtfh', 22, note='10 位图幅号，多个用半角逗号；1:5万/1:10万/1:25万 必填'),
    col('备注', 'bz', 30), col('钻探(米)', 'zt', 10), col('坑探(米)', 'kt', 10),
    col('槽探(m³)', 'ct', 10), col('浅井(米)', 'qj', 10)]

COLS['附表1-1'] = [
    col('序号', 'seq', 6), col('项目名称', 'xmname', 36, req=True), col('项目类别', 'xmcate', 10),
    col('负责人姓名', 'fzrxm', 12), col('负责人手机', 'fzrdh', 14),
    col('省份', 'sssf', 12, req=True), col('市州', 'ssds', 12, req=True),
    col('中央财政(万元)', 'zycz', 14), col('地方财政(万元)', 'dfcz', 14), col('社会资金(万元)', 'shzj', 14),
    col('资金大类', 'zjzxdl', 18, req=True), col('钻探(米)', 'zt', 10), col('坑探(米)', 'kt', 10),
    col('槽探(m³)', 'ct', 10), col('浅井(米)', 'qj', 10), col('备注', 'bz', 30)]

COLS['附表2'] = [
    col('序号', 'seq', 6), col('项目名称', 'xmname', 36, req=True), col('项目类别', 'xmcate', 10),
    col('省份', 'dwsssf', 12, req=True), col('市州', 'dwsssq', 12, req=True), col('县区', 'dwssqx', 12, req=True),
    col('矿业权编号', 'kyqid', 20, note='多个用分号分隔'),
    col('勘查区块面积(km²)', 'kcqkmj', 16, req=True),
    col('负责人姓名', 'fzrxm', 12), col('负责人手机', 'fzrdh', 14),
    col('中央财政类型', 'zyczcode', 16), col('中央财政金额(万元)', 'zycztr', 16),
    col('地方财政类型', 'dfczcode', 16), col('地方财政金额(万元)', 'dfcztr', 16),
    col('国有地勘单位金额', 'gydktr', 14), col('国有地勘单位名称', 'gydktr_tzzt', 22),
    col('国有企业金额', 'gnqytr', 14), col('国有企业名称', 'gnqytr_tzzt', 22),
    col('民营企业金额', 'myqytr', 14), col('民营企业名称', 'myqytr_tzzt', 22),
    col('个人金额', 'grtr', 12), col('个人名称', 'grtr_tzzt', 20),
    col('港澳台企业金额', 'gattr', 14), col('港澳台企业名称', 'gattr_tzzt', 22),
    col('其它涉外企业金额', 'qtxwzjtr', 16), col('其它涉外企业名称', 'qtxwzjtr_tzzt', 22),
    col('其它金额', 'qttrjr', 12), col('其它名称', 'qttrjr_tzzt', 20),
    col('钻探(米)', 'zt', 10), col('坑探(米)', 'ks', 10),
    col('槽探(m³)', 'ct', 10), col('浅井(米)', 'qz', 10),
    col('本年完成阶段性勘查矿产地', 'bnwc', 22), col('重要成果项目', 'zdcg', 14),
    col('新增矿产地类型', 'bnxfx', 20),
    col('附件文件路径', 'filePath', 30, note='.doc/.docx ≤1M；脚本暂不支持上传附件，需在系统中手工上传'),
    col('经度1(度.分.秒.秒小数)', 'lon1', 20, note='如 112.30.15.25；最多 4 组，首尾闭合'),
    col('纬度1(度.分.秒.秒小数)', 'lat1', 20), col('经度2', 'lon2', 16), col('纬度2', 'lat2', 16),
    col('经度3', 'lon3', 16), col('纬度3', 'lat3', 16), col('经度4', 'lon4', 16), col('纬度4', 'lat4', 16),
    col('备注', 'bz', 30)]

COLS['附表2_矿种'] = [
    col('序号', 'seq', 6), col('项目名称', 'xmname', 36, req=True, note='与「附表2」完全一致'),
    col('矿种名称', 'kzname', 18, req=True), col('矿种码', 'kzxlcode', 14, note='可留空，按名称匹配；重名必须填码'),
    col('计量单位', 'jldw', 14, note='脚本按矿种码自动取，无需手填'),
    col('探明资源量', 'tmzyl', 14), col('控制资源量', 'kzzyl', 14), col('推断资源量', 'tdzyl', 14),
    col('矿产规模', 'gmstr', 12), col('勘查阶段', 'jdcode', 12)]

COLS['附表2_累计矿种'] = [
    col('序号', 'seq', 6), col('项目名称', 'xmname', 36, req=True),
    col('矿种名称', 'kzname', 18, req=True), col('矿种码', 'kzxlcode', 14), col('计量单位', 'jldw', 14),
    col('探明资源量', 'tmzyl', 14), col('控制资源量', 'kzzyl', 14), col('推断资源量', 'tdzyl', 14),
    col('矿产规模', 'gmstr', 12), col('勘查阶段', 'jdcode', 12)]

COLS['附表6'] = [
    col('序号', 'seq', 6), col('项目名称', 'xmname', 36, req=True), col('项目类别', 'xmcate', 10),
    col('省份', 'sssf', 12, req=True), col('市州', 'ssds', 12, req=True), col('县区', 'ssxq', 12, req=True),
    col('负责人姓名', 'fzrxm', 12), col('负责人手机', 'fzrdh', 14),
    col('中央财政(万元)', 'zycz', 14), col('地方财政(万元)', 'dfcz', 14), col('社会资金(万元)', 'shzj', 14),
    col('资金指向大类', 'dl', 20, req=True), col('资金指向小类', 'xl', 26, req=True),
    col('资金指向比例尺', 'blc', 16, req=True),
    col('工作类别码', 'sghgzlbblc', 12, req=True, note='0100…0500，见「列映射」'),
    col('本年度完成面积(k㎡)', 'nowyear', 18, note='非负整数'),
    col('项目图幅号', 'xmtfh', 22, req=True, note='无图幅号填 0'),
    col('经度1', 'lon1', 20, req=True, note='度.分.秒.秒小数'), col('纬度1', 'lat1', 20, req=True),
    col('经度2', 'lon2', 16, req=True), col('纬度2', 'lat2', 16, req=True),
    col('经度3', 'lon3', 16, req=True), col('纬度3', 'lat3', 16, req=True),
    col('经度4', 'lon4', 16, req=True, note='必须与第 1 点相同（首尾闭合）'), col('纬度4', 'lat4', 16, req=True),
    col('备注', 'bz', 30)]

COLS['附表7'] = [
    col('序号', 'seq', 6), col('项目名称', 'xmname', 36, req=True),
    col('省份', 'sssf', 12, req=True), col('市州', 'ssds', 12, req=True), col('县区', 'ssxq', 12, req=True),
    col('负责人姓名', 'fzrxm', 12), col('负责人手机', 'fzrdh', 14),
    col('工作大类', 'zjzxdl', 20, req=True),
    col('中央财政(万元)', 'zycz', 14), col('地方财政(万元)', 'dfcz', 14), col('社会资金(万元)', 'shzj', 14)]

COLS['附表9'] = [
    col('序号', 'seq', 6), col('项目编号', 'xmcode', 16), col('项目性质', 'xmcate', 10),
    col('项目名称', 'xmname', 36, req=True), col('项目类型', 'xmlx', 26, req=True),
    col('项目所处阶段', 'jdcode', 14, req=True),
    col('项目所在国家', 'conname', 20, req=True), col('国家码', 'concode', 12, note='可留空，按名称匹配'),
    col('项目所在省市', 'province', 22, req=True, note='手填文本'),
    col('出资人', 'czr', 24, req=True), col('勘查单位', 'zjgsdw', 24, req=True),
    col('中心坐标', 'coopoint', 24, note='度.分.秒.秒小数'),
    col('社会资金投入(万元)', 'shzjtr', 16), col('地方财政投入(万元)', 'dfcztr', 16),
    col('投资额度(万元)', 'hj', 14),
    col('钻探(米)', 'zt', 10), col('坑探(米)', 'kt', 10), col('槽探(m³)', 'ct', 10), col('浅井(米)', 'qj', 10),
    col('备注', 'bz', 30)]

COLS['附表9_矿种'] = [
    col('序号', 'seq', 6), col('项目名称', 'xmname', 36, req=True),
    col('矿种名称', 'kzname', 18, req=True), col('矿种码', 'kzxlcode', 14),
    col('平均品位', 'pjpw', 14, req=True), col('已提交', 'sssjys', 14, req=True),
    col('已控制', 'sss', 14, req=True), col('矿床规模', 'kcgmxsz', 16, req=True)]

COLS['附表9_累计矿种'] = [
    col('序号', 'seq', 6), col('项目名称', 'xmname', 36, req=True),
    col('矿种名称', 'kzname', 18, req=True), col('矿种码', 'kzxlcode', 14),
    col('已提交', 'sssjyslj', 14, req=True), col('已控制', 'ssslj', 14, req=True),
    col('矿床规模', 'kcgmxszlj', 16, req=True)]

COLS['附表10'] = [
    col('中央财政投入(万元)', 'zycz', 18), col('地方财政投入(万元)', 'dfcz', 18),
    col('社会资金投入(万元)', 'qtzj', 18), col('本年投入资金(万元)', 'hj', 18),
    col('区域地质(种)', 'qydz', 14), col('矿产地质(种)', 'kcdz', 14), col('油气地质(种)', 'yqdz', 14),
    col('海洋地质(种)', 'hydz', 14), col('水文工程(种)', 'swgc', 14), col('环境灾害(种)', 'hjzh', 14),
    col('物化遥(种)', 'yfw', 14), col('地质科研(种)', 'dzky', 14), col('其他(种)', 'qt', 12),
    col('合计(种)', 'hj2', 12), col('保护(种)', 'bh', 12), col('保密(种)', 'bm', 12), col('总数(种)', 'zs', 12),
    col('利用人次', 'lyrc', 12), col('利用份次', 'lyfc', 12), col('利用件次', 'lyjc', 12),
    col('网站点击数', 'wzdjs', 14), col('地质资料总量(种)', 'dzzlzj', 18),
    col('累计数字化数量(种)', 'ljsz', 20), col('当年数字化数量(种)', 'dnsjhsl', 20),
    col('备注', 'bz', 30)]

NOTES = {
    '附表1': '附表1 基础地质调查完成情况表｜长表：一个项目多行，每行一个工作类别；资金指向三列填项目主类别。',
    '附表1-1': '附表1-1 基础地质附表（地质科学研究与技术方法创新）｜一个项目一行。',
    '附表2': '附表2 矿产勘查资金和主要工作量完成情况表｜一个项目一行；矿种明细见「附表2_矿种」「附表2_累计矿种」。',
    '附表2_矿种': '附表2 本年新增查明资源量｜一个矿种一行；空白资源量按 0 处理。',
    '附表2_累计矿种': '附表2 累计查明资源量矿种行。',
    '附表6': '附表6 水工环地质调查评价｜长表；坐标至少 4 点且首尾闭合；完成面积非负整数；图幅号无数据填 0。',
    '附表7': '附表7 自然资源综合调查等数据填报表｜一个项目一行。',
    '附表9': '附表9 境外矿产资源勘查｜一个项目一行；矿种明细见「附表9_矿种」「附表9_累计矿种」。',
    '附表9_矿种': '附表9 本年新增资源量矿种行。',
    '附表9_累计矿种': '附表9 累计查明资源量矿种行。',
    '附表10': '附表10 地质资料信息管理情况统计表｜单位级一条记录（不按项目）。',
}

EXAMPLES = {
    '附表1': {'序号': 1, '项目名称': '【示例】某某县区域地球化学调查', '项目类别': '新开', '省份': '浙江省',
              '市州': '杭州市', '县区': '建德市', '负责人姓名': '张三', '负责人手机': '13800000000',
              '中央财政(万元)': 0, '地方财政(万元)': 50, '社会资金(万元)': 0,
              '资金指向大类': '区域地球化学调查', '资金指向小类': '区域地球化学调查', '资金指向比例尺': '1:1万',
              '工作类别码': '0301', '本年完成图幅数': 2, '本年完成面积(k㎡)': 120.5,
              '本年实施图幅数': 2, '本年实施面积(k㎡)': 120.5, '项目图幅号': '', '备注': '示例行，导入时自动跳过',
              '钻探(米)': 0, '坑探(米)': 0, '槽探(m³)': 0, '浅井(米)': 0},
    '附表1-1': {'序号': 1, '项目名称': '【示例】某地区地质调查技术方法研究', '项目类别': '新开',
                '负责人姓名': '张三', '负责人手机': '13800000000', '省份': '浙江省', '市州': '杭州市',
                '中央财政(万元)': 10, '地方财政(万元)': 0, '社会资金(万元)': 0, '资金大类': '技术方法创新',
                '钻探(米)': 0, '坑探(米)': 0, '槽探(m³)': 0, '浅井(米)': 0, '备注': '示例行，导入时自动跳过'},
    '附表2': {'序号': 1, '项目名称': '【示例】某矿区煤炭普查', '项目类别': '新开', '省份': '浙江省',
              '市州': '杭州市', '县区': '建德市', '矿业权编号': 'T3300002026001', '勘查区块面积(km²)': 15.6,
              '负责人姓名': '张三', '负责人手机': '13800000000',
              '中央财政类型': '中央地勘基金', '中央财政金额(万元)': 200,
              '地方财政类型': '属地化地勘费', '地方财政金额(万元)': 50,
              '钻探(米)': 1500, '坑探(米)': 0, '槽探(m³)': 500, '浅井(米)': 0,
              '本年完成阶段性勘查矿产地': '否', '重要成果项目': '否', '新增矿产地类型': '都不是',
              '经度1(度.分.秒.秒小数)': '119.30.00.00', '纬度1(度.分.秒.秒小数)': '29.30.00.00',
              '经度2': '119.31.00.00', '纬度2': '29.30.00.00', '经度3': '119.31.00.00', '纬度3': '29.31.00.00',
              '经度4': '119.30.00.00', '纬度4': '29.30.00.00', '备注': '示例行，导入时自动跳过'},
    '附表2_矿种': {'序号': 1, '项目名称': '【示例】某矿区煤炭普查', '矿种名称': '煤田', '矿种码': '01100001',
                   '探明资源量': 500, '控制资源量': 300, '推断资源量': 200, '矿产规模': '小型', '勘查阶段': '普查'},
    '附表2_累计矿种': {'序号': 1, '项目名称': '【示例】某矿区煤炭普查', '矿种名称': '煤田', '矿种码': '01100001',
                       '探明资源量': 800, '控制资源量': 500, '推断资源量': 300, '矿产规模': '小型', '勘查阶段': '普查'},
    '附表6': {'序号': 1, '项目名称': '【示例】某县水文地质调查', '项目类别': '新开', '省份': '浙江省',
              '市州': '杭州市', '县区': '建德市', '负责人姓名': '张三', '负责人手机': '13800000000',
              '中央财政(万元)': 0, '地方财政(万元)': 80, '社会资金(万元)': 0,
              '资金指向大类': '水文地质调查评价', '资金指向小类': '水文地质调查', '资金指向比例尺': '1:1万',
              '工作类别码': '0100', '本年度完成面积(k㎡)': 35, '项目图幅号': '0',
              '经度1': '120.12.30.00', '纬度1': '29.30.00.00', '经度2': '120.13.30.00', '纬度2': '29.30.00.00',
              '经度3': '120.13.30.00', '纬度3': '29.31.00.00', '经度4': '120.12.30.00', '纬度4': '29.30.00.00',
              '备注': '示例行，导入时自动跳过'},
    '附表7': {'序号': 1, '项目名称': '【示例】某县自然资源综合调查', '省份': '浙江省', '市州': '杭州市',
              '县区': '建德市', '负责人姓名': '张三', '负责人手机': '13800000000', '工作大类': '自然资源综合调查',
              '中央财政(万元)': 30, '地方财政(万元)': 0, '社会资金(万元)': 0},
    '附表9': {'序号': 1, '项目性质': '新开', '项目名称': '【示例】某国煤炭勘查项目',
              '项目类型': '预查、普查和详查项目', '项目所处阶段': '普查', '项目所在国家': '澳大利亚',
              '项目所在省市': '西澳州', '出资人': '示例矿业有限公司', '勘查单位': '某某地质勘查院',
              '中心坐标': 'E120°12′30〃N29°30′00〃', '社会资金投入(万元)': 500, '地方财政投入(万元)': 0,
              '投资额度(万元)': 500, '钻探(米)': 2000, '坑探(米)': 0, '槽探(m³)': 0, '浅井(米)': 0,
              '备注': '示例行，导入时自动跳过'},
    '附表9_矿种': {'序号': 1, '项目名称': '【示例】某国煤炭勘查项目', '矿种名称': '煤田', '矿种码': '01100001',
                   '平均品位': 1.0, '已提交': 5, '已控制': 3, '矿床规模': '小型'},
    '附表9_累计矿种': {'序号': 1, '项目名称': '【示例】某国煤炭勘查项目', '矿种名称': '煤田', '矿种码': '01100001',
                       '已提交': 10, '已控制': 5, '矿床规模': '小型'},
    '附表10': {'中央财政投入(万元)': 200, '地方财政投入(万元)': 100, '社会资金投入(万元)': 50,
               '本年投入资金(万元)': 350, '区域地质(种)': 10, '矿产地质(种)': 20, '油气地质(种)': 5,
               '海洋地质(种)': 2, '水文工程(种)': 8, '环境灾害(种)': 6, '物化遥(种)': 4, '地质科研(种)': 3,
               '其他(种)': 2, '合计(种)': 60, '保护(种)': 5, '保密(种)': 3, '总数(种)': 68,
               '利用人次': 50, '利用份次': 80, '利用件次': 90, '网站点击数': 1000,
               '地质资料总量(种)': 500, '累计数字化数量(种)': 300, '当年数字化数量(种)': 50,
               '备注': '示例行，导入时自动跳过'},
}

# 字典页
prov = load('省份.csv')[1:]
xl1 = load('附表1_小类.csv')[1:]
blc1 = load('附表1_比例尺.csv')[1:]
xl6 = load('附表6_小类.csv')[1:]
blc6 = load('附表6_比例尺.csv')[1:]
kz = load('矿种.csv')[1:]
cz = load('财政投入.csv')[1:]
gj = load('国家.csv')[1:]

DICT_TABS = [
    ('字典_省份', ['省码', '省份'], prov),
    ('字典_附表1小类', ['大类码', '小类码', '小类名称'], xl1),
    ('字典_附表1比例尺', ['小类码', '比例尺码', '比例尺名称', '类型'], blc1),
    ('字典_附表6小类', ['大类码', '小类码', '小类名称'], xl6),
    ('字典_附表6比例尺', ['小类码', '比例尺码', '比例尺名称'], blc6),
    ('字典_矿种', ['矿种码', '父级码', '矿种名称', '计量单位', 'dtype', 'mtype', 'xtype'], kz),
    ('字典_财政投入', ['类型', '码', '名称'], cz),
    ('字典_国家', ['国家码', '国家名称', '简称'], gj),
]
for name, header, rows in DICT_TABS:
    ws = wb.create_sheet(name)
    for i, h in enumerate(header, 1):
        c = ws.cell(row=1, column=i, value=h)
        c.fill, c.font, c.border = HDR, HDR_FONT, BORDER
    for r, row in enumerate(rows, 2):
        for i, v in enumerate(row, 1):
            ws.cell(row=r, column=i, value=v).border = BORDER
    ws.freeze_panes = 'A2'
    for i in range(1, len(header) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 16

wb.defined_names['省份列表'] = DefinedName('省份列表', attr_text=f'字典_省份!$B$2:$B${len(prov) + 1}')
wb.defined_names['附表1小类列表'] = DefinedName('附表1小类列表', attr_text=f'字典_附表1小类!$C$2:$C${len(xl1) + 1}')
wb.defined_names['附表1比例尺列表'] = DefinedName('附表1比例尺列表', attr_text=f'字典_附表1比例尺!$C$2:$C${len(blc1) + 1}')
wb.defined_names['附表6小类列表'] = DefinedName('附表6小类列表', attr_text=f'字典_附表6小类!$C$2:$C${len(xl6) + 1}')
wb.defined_names['附表6比例尺列表'] = DefinedName('附表6比例尺列表', attr_text=f'字典_附表6比例尺!$C$2:$C${len(blc6) + 1}')
wb.defined_names['矿种列表'] = DefinedName('矿种列表', attr_text=f'字典_矿种!$C$2:$C${len(kz) + 1}')
wb.defined_names['国家列表'] = DefinedName('国家列表', attr_text=f'字典_国家!$B$2:$B${len(gj) + 1}')
zy_n = sum(1 for r in cz if r[0] == '中央财政')
wb.defined_names['中央财政类型'] = DefinedName('中央财政类型', attr_text=f'字典_财政投入!$C$2:$C${zy_n + 1}')
wb.defined_names['地方财政类型'] = DefinedName('地方财政类型', attr_text=f'字典_财政投入!$C${zy_n + 2}:$C${len(cz) + 1}')

DV = {
    'xmcate': DataValidation(type='list', formula1='"新开,续作"', allow_blank=True),
    'sssf': DataValidation(type='list', formula1='=省份列表', allow_blank=True),
    'zjzxdl1': DataValidation(type='list', formula1='=附表1小类列表', allow_blank=True),
    'zjzxblc1': DataValidation(type='list', formula1='=附表1比例尺列表', allow_blank=True),
    'xl6': DataValidation(type='list', formula1='=附表6小类列表', allow_blank=True),
    'blc6': DataValidation(type='list', formula1='=附表6比例尺列表', allow_blank=True),
    'kz': DataValidation(type='list', formula1='=矿种列表', allow_blank=True),
    'gj': DataValidation(type='list', formula1='=国家列表', allow_blank=True),
    'zy': DataValidation(type='list', formula1='=中央财政类型', allow_blank=True),
    'df': DataValidation(type='list', formula1='=地方财政类型', allow_blank=True),
    'sz': DataValidation(type='list', formula1='"大型,中型,小型,其它"', allow_blank=True),
    'jd2': DataValidation(type='list', formula1='"普查,详查,勘探"', allow_blank=True),
    'jd9': DataValidation(type='list', formula1='"预查,普查,详查,勘探"', allow_blank=True),
    'yn': DataValidation(type='list', formula1='"是,否"', allow_blank=True),
    'xfx': DataValidation(type='list', formula1='"新发现矿产地,提高规模级别矿产地,都不是"', allow_blank=True),
    'xmlx': DataValidation(type='list', formula1='"地质调查与评价项目,预查、普查和详查项目,勘探和矿山建设项目,综合研究和信息服务项目"', allow_blank=True),
}

VALIDATE = [
    ('附表1', {'项目类别': 'xmcate', '省份': 'sssf', '资金指向小类': 'zjzxdl1', '资金指向比例尺': 'zjzxblc1'}),
    ('附表1-1', {'项目类别': 'xmcate', '省份': 'sssf'}),
    ('附表2', {'项目类别': 'xmcate', '省份': 'sssf', '中央财政类型': 'zy', '地方财政类型': 'df',
               '本年完成阶段性勘查矿产地': 'yn', '重要成果项目': 'yn', '新增矿产地类型': 'xfx'}),
    ('附表2_矿种', {'矿种名称': 'kz', '矿产规模': 'sz', '勘查阶段': 'jd2'}),
    ('附表2_累计矿种', {'矿种名称': 'kz', '矿产规模': 'sz', '勘查阶段': 'jd2'}),
    ('附表6', {'项目类别': 'xmcate', '省份': 'sssf', '资金指向小类': 'xl6', '资金指向比例尺': 'blc6'}),
    ('附表7', {'省份': 'sssf'}),
    ('附表9', {'项目性质': 'xmcate', '项目类型': 'xmlx', '项目所处阶段': 'jd9', '项目所在国家': 'gj'}),
    ('附表9_矿种', {'矿种名称': 'kz'}),
    ('附表9_累计矿种', {'矿种名称': 'kz'}),
]

VALIDATE_MAP = dict(VALIDATE)

for name, cols in COLS.items():
    ws = wb.create_sheet(name)
    ws['A1'] = NOTES[name]
    ws['A1'].font = NOTE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(4, len(cols)))
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=2, column=i, value=('*' if c['req'] else '') + c['header'])
        cell.fill, cell.border = HDR, BORDER
        cell.font = HDR_FONT
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = c['width']
        if c['note']:
            cell.comment = Comment(c['note'], '模板')
    ws.freeze_panes = 'A3'
    ws.row_dimensions[2].height = 34

    heads = {c['header']: i for i, c in enumerate(cols, 1)}
    for h, v in EXAMPLES[name].items():
        cell = ws.cell(row=3, column=heads[h], value=v)
        cell.fill, cell.font = EX_FILL, EX_FONT

    for header, dv_key in VALIDATE_MAP.get(name, {}).items():
        dv = DV[dv_key]
        ws.add_data_validation(dv)
        letter = get_column_letter(heads[header])
        dv.add(f'{letter}3:{letter}402')

# 说明页
ws = wb.create_sheet('说明', 0)
lines = [
    ('填报模板使用说明', 16, True), ('', 11, False),
    ('一、结构', 12, True),
    ('含 7 张可填附表（1、1-1、2、6、7、9、10）及附表2/9 的矿种明细子表，另有「列映射」与 8 张字典页。', 10, False),
    ('附表3、4、5 由系统按附表2/9 派生，不提供填报入口，本模板不含。', 10, False), ('', 11, False),
    ('二、填写规则', 12, True),
    ('1. 表头带 * 的为必填；灰底批注写明格式。', 10, False),
    ('2. 金额、面积保留 1 位小数；图幅数、人次等为整数。', 10, False),
    ('3. 坐标格式「度.分.秒.秒小数」，如 112.30.15.25；经纬成对。', 10, False),
    ('4. 项目图幅号为 10 位编码（GB/T 13989），多个用半角逗号。', 10, False),
    ('5. 带「码」的列可留空，脚本按名称匹配字典；匹配不到会报错并提示填码。', 10, False),
    ('6. 附表1、6 是长表：同一项目多行时项目名称必须完全一致。', 10, False),
    ('7. 附表2/9 的矿种明细靠「项目名称」关联主表。', 10, False),
    ('8. 附表6 坐标至少 4 点、第 4 点与第 1 点相同；完成面积非负整数；图幅号无数据填 0。', 10, False),
    ('9. 各表第 3 行为浅黄色示例，正式填报前请删除；脚本也会自动跳过【示例】行。', 10, False), ('', 11, False),
    ('三、导入与提交', 12, True),
    ('1. 脚本默认 dry-run，只做校验；加 --apply 才保存草稿。', 10, False),
    ('2. 保存后可在系统中修改；「提交上报」必须人工点击，提交后数据锁定。', 10, False),
    ('3. 保存后务必回读核对，矩阵按位置对齐，错位会串行。', 10, False), ('', 11, False),
    ('四、字典', 12, True),
    ('字典页来自系统接口导出，系统更新后可运行 scripts/kctb.py refresh-dicts 重新抓取。', 10, False),
]
r = 1
for text, size, bold in lines:
    c = ws.cell(row=r, column=1, value=text)
    c.font = Font(size=size, bold=bold)
    r += 1
ws.column_dimensions['A'].width = 110

# 列映射
ws = wb.create_sheet('列映射')
for i, h in enumerate(['工作表', '列序', '中文列名', '系统字段名', '必填', '说明'], 1):
    c = ws.cell(row=1, column=i, value=h)
    c.fill, c.font, c.border = HDR, HDR_FONT, BORDER
row = 2
for sheet, cols in COLS.items():
    for i, c in enumerate(cols, 1):
        for j, v in enumerate([sheet, i, c['header'], c['field'], '是' if c['req'] else '', c['note'] or ''], 1):
            ws.cell(row=row, column=j, value=v).border = BORDER
        row += 1
for i, w in enumerate([16, 6, 24, 18, 6, 60], 1):
    ws.column_dimensions[get_column_letter(i)].width = w
ws.freeze_panes = 'A2'

ORDER = ['说明'] + list(COLS) + ['列映射'] + [d[0] for d in DICT_TABS]
wb._sheets = [wb[n] for n in ORDER]
wb.active = 0

os.makedirs(os.path.dirname(OUT), exist_ok=True)
wb.save(OUT)
print('已生成', OUT)
