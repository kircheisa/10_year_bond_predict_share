# -*- coding: utf-8 -*-
"""生成 data_new/out/模型参数配置.xlsx（各模型实际运行参数）"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

wb = Workbook()
HDR_FILL = PatternFill('solid', fgColor='1F4E79')
HDR_FONT = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
TITLE = Font(name='微软雅黑', size=13, bold=True, color='1F4E79')
GRP = Font(name='微软雅黑', size=11, bold=True, color='1F4E79')
BODY = Font(name='微软雅黑', size=10)
NOTE = Font(name='微软雅黑', size=9, color='64748B')
CEN = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)
THIN = Border(*[Side(style='thin', color='D9D9D9')] * 4)


def style_head(ws, row, heads):
    for c, h in enumerate(heads, 1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = CEN
        cell.border = THIN


def write_groups(ws, groups, start=4):
    r = start
    for grp, rows, note in groups:
        ws.cell(row=r, column=1, value=grp).font = GRP
        for c in range(1, 6):
            ws.cell(row=r, column=c).fill = PatternFill('solid', fgColor='DCE6F1')
        r += 1
        for row in rows:
            for c, v in enumerate(row, 1):
                cell = ws.cell(row=r, column=c, value=v)
                cell.font = BODY
                cell.border = THIN
                cell.alignment = LEFT if c in (1, 5) else CEN
            r += 1
        if note:
            ws.cell(row=r, column=1, value=note).font = NOTE
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
            ws.cell(row=r, column=1).alignment = LEFT
            ws.row_dimensions[r].height = 30
            r += 1
    return r


XGB = [
    ['XGB', 'max_depth', '3', '3', '树最大深度'],
    ['XGB', 'n_estimators', '600', '600', '树数量（40脚本 PARAMS）'],
    ['XGB', 'learning_rate', '0.05', '0.05', '学习率'],
    ['XGB', 'min_child_weight', '8.0', '8.0', '叶子节点最小样本权重'],
    ['XGB', 'reg_alpha', '0.5', '0.5', 'L1 正则'],
    ['XGB', 'reg_lambda', '2.0', '2.0', 'L2 正则'],
    ['XGB', 'subsample', '0.8', '0.8', '行采样比例'],
    ['XGB', 'colsample_bytree', '0.8', '0.8', '列采样比例'],
    ['XGB', 'tree_method', 'hist', 'hist', '直方图算法'],
    ['XGB', 'device', '自动（GPU可用则cuda，否则cpu）', 'cpu', '40脚本 _xgb_device() 自动探测'],
    ['XGB', 'random_state', '42', '42', '随机种子'],
    ['XGB', 'eval_metric', 'logloss', 'logloss', '评估指标'],
    ['XGB', 'n_jobs', '4', '4', '并行线程'],
    ['XGB', '训练窗', '756交易日（约3年）', '756', '滚动训练窗口，测试段起点2018-01-01'],
    ['XGB', '重训步长', '63交易日（约1季度）', '63', '每个测试段长度'],
    ['XGB', 'purge', 'h（剔除训练窗尾部h行）', '0', '防止标签跨入测试期（look-ahead 修复）'],
    ['XGB', 'scale_pos_weight', '自动（按训练窗类频）', '0', '每个fold按负类/正类比例自动设置'],
    ['XGB', '特征', 'Top30 / 全量（当前含净买入43v4）', '43v2_features.csv', '21脚本用43v2；40脚本读取43v4nb特征'],
    ['XGB', '标签死区', '|Δ|<2bp 权重0.3', '0.3', '30脚本：死区样本降权'],
]
NN = [
    ['NN', 'seq_len', '60', '60', '滑动窗口长度（交易日）'],
    ['NN', 'hidden_size', '64', '32', 'GRU 隐层维度（40脚本覆盖默认值）'],
    ['NN', 'gru_layers', '2', '2', 'GRU 层数'],
    ['NN', 'n_blocks', '1', '1', 'Inception 块数'],
    ['NN', 'dropout', '0.5', '0.5', 'Dropout 比例'],
    ['NN', 'top_k', '30', '30', '按 XGB 重要性取 Top30 特征（训练窗内选，无选择泄漏）'],
    ['NN', 'lr', '5e-4', '1e-3', '学习率（40脚本覆盖）'],
    ['NN', 'weight_decay', '1e-4', '1e-4', 'AdamW 权重衰减'],
    ['NN', 'epochs', '80', '80', '最大训练轮数'],
    ['NN', 'batch_size', '32', '32', '批大小'],
    ['NN', 'patience', '12', '12', '早停耐心'],
    ['NN', 'min_epochs', '10', '10', '最小训练轮数'],
    ['NN', 'val_rate', '0.2', '0.2', '验证集比例'],
    ['NN', 'label_smoothing', '0.05', '0.05', '标签平滑'],
    ['NN', 'class_weight', 'True', 'True', '类别权重'],
    ['NN', 'n_seeds', '3（seed=42, 1042, 2042）', '3', '3-seed 集成，概率取均值'],
    ['NN', 'max_train_days', '1260（约5年）', '1260', '训练窗口上限'],
    ['NN', 'purge_gap', 'seq_len=60', '-1→60', '训练段尾部剔除60行，防标签跨入测试期'],
    ['NN', 'noise_std / grad_clip / min_lr', '0.0 / 1.0 / 1e-5', '同左', '噪声/梯度裁剪/最小学习率'],
    ['NN', 'device', 'cuda 若可用否则 cpu', 'cpu', '当前机器 GPU torch 加载失败，实际用 CPU'],
]
FUSION = [
    ['融合', '融合概率', '(p_xgb + p_nn)/2', '—', 'NN 不可用时退化为 XGB（--no-nn）'],
    ['融合', '方向阈值', '0.5', '0.5', '≥0.5=下行(债涨)，<0.5=上行(债跌)'],
    ['融合', '强烈看下行', 'p ≥ 0.75', '—', '分级规则'],
    ['融合', '看下行', '0.60 ≤ p < 0.75', '—', '分级规则'],
    ['融合', '观望', '0.40 ≤ p < 0.60', '—', '观望带'],
    ['融合', '看上行', '0.25 ≤ p < 0.40', '—', '分级规则'],
    ['融合', '强烈看上行', 'p < 0.25', '—', '分级规则'],
]
LLM = [
    ['LLM', '模型', 'glm-5.3-flash（智谱 API）', '—', '大模型版本'],
    ['LLM', '新闻来源', '中国货币网/东财/新浪 快讯', '—', '多源抓取，命中关键词的快讯'],
    ['LLM', '新闻样本', '最新30条', '30', '送入 GLM 的快讯条数'],
    ['LLM', 'MAX_ADJ', '±0.08', '0.08', '修正概率 = clip(融合概率 + clip(调整量,±0.08), 0.02, 0.98)'],
    ['LLM', '概率上下限', '0.02 ~ 0.98', '—', '修正后概率裁剪范围'],
    ['LLM', '分级', '与融合共用 grade()', '—', '修正后概率重新分级'],
    ['LLM', '历史回测', '无（待积累）', '—', '逐日新闻无历史数据，2026-12-16 起积累'],
]

groups = [
    ('XGB（40脚本现场训练，主模型）', XGB,
     '注：40脚本每次预测现场训练 XGB（不复用旧模型）；纯 XGB 回测见 21 脚本（n_estimators=600）。'),
    ('NN / BiGRU（40脚本现场训练，3-seed 集成）', NN,
     '注：40脚本复用 17 脚本模型结构（BiGRU+Inception+SelfAttention），现场训练并按发出日缓存权重。'),
    ('融合信号', FUSION,
     '注：模型考核口径=方向命中率；隐含点位=当前值+(1−2p)×近两年该周期变动中位数，仅为示意值，非点位预测。'),
    ('LLM 修正（41脚本，仅供参考）', LLM,
     '注：LLM 只做小幅倾斜、不可翻转量级；修正结果未经历史回测验证。'),
]

ws = wb.active
ws.title = '模型参数总表'
ws['A1'] = '十年期国债方向预测系统 · 各模型参数配置（实际运行值）'
ws['A1'].font = TITLE
style_head(ws, 3, ['模型', '参数', '实际使用值', '脚本默认值', '说明'])
write_groups(ws, groups)
for col, w in zip('ABCDE', [26, 26, 34, 26, 62]):
    ws.column_dimensions[col].width = w
ws.freeze_panes = 'A4'

ws2 = wb.create_sheet('回测与考核口径')
ws2['A1'] = '回测与考核口径说明'
ws2['A1'].font = TITLE
style_head(ws2, 3, ['项目', '说明'])
backtest = [
    ('滚动样本外(OOS)', '每测试段只用之前数据训练，预测段不参与训练；21脚本XGB、17脚本NN同fold'),
    ('训练窗', 'XGB 756交易日；NN 1260交易日（上限）'),
    ('purge', 'XGB 训练窗尾部剔除 h 行；NN 剔除 seq_len=60 行——防止标签跨入测试期'),
    ('测试段步长', '63交易日（约1季度重训一次）'),
    ('标签', '未来 h 日收益率较当前下行=1、上行=0；|Δ|<2bp 死区样本权重0.3'),
    ('融合概率', '(XGB概率+NN概率)/2，阈值0.5判方向'),
    ('多数类基线', '样本期出现最多方向的占比——判断准确率是否只是跟涨/跟跌'),
    ('考核指标', '方向命中率（预测方向 vs 真实方向），不考核点位 bp 误差'),
    ('实盘台账', '2026-12-16 起逐日记录，h10 到期后回填真实值并判定方向命中；12-30 出第一个考核节点'),
    ('LLM修正', '依赖逐日新闻，无历史回测，标注"待积累"'),
]
for i, (k, v) in enumerate(backtest, 4):
    c1 = ws2.cell(row=i, column=1, value=k)
    c1.font = BODY
    c1.border = THIN
    c2 = ws2.cell(row=i, column=2, value=v)
    c2.font = BODY
    c2.border = THIN
    c2.alignment = LEFT
ws2.column_dimensions['A'].width = 22
ws2.column_dimensions['B'].width = 95

out = 'data_new/out/模型参数配置.xlsx'
wb.save(out)
print('saved', out)
