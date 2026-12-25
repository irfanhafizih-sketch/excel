"""Single source of truth for sheet names, capacities and column letters of the entry book."""

ENTRY_FILE = 'A076-1_录入本.xlsx'
REPORT_FILE = 'A076-2_报表本.xlsx'

# ---- sheet names (录入本)
JC = '基础资料'
DP = '店铺仓库'
ZJ = '资金台帐'
BZ = '保证金台账'
CG = '采购入库'
XS = '销售出库'
DB = '仓库调拨'
ZW = '粘贴_账务明细'
YX = '粘贴_营销活动'
FH = '粘贴_服务费返还'
ENTRY_SHEETS = [JC, DP, ZJ, BZ, CG, XS, DB, ZW, YX, FH]

# ---- 基础资料 blocks
ACC0, ACC1 = 5, 28          # 资金账户 rows (24 slots); 合计 on ACC1+1
ACC_TOTAL = ACC1 + 1
CAT_TITLE, CAT_HEAD, CAT0, CAT1 = 31, 32, 33, 62      # 收支类别 (30 slots)
MAP_TITLE, MAP_HEAD, MAP0, MAP1 = 64, 65, 66, 105     # 拼多多账务类型对照 (40 slots)
EXP0, EXP1 = 5, 54          # 费用项目 G
PTY0, PTY1 = 5, 404         # 往来单位 I..N
PRD0, PRD1 = 5, 304         # 商品 P..AB
N_WH = 4                    # warehouse slots (期初 columns T..W)
PRD_WH_COLS = ['T', 'U', 'V', 'W']

# ---- 店铺仓库 blocks
ST0, ST1 = 5, 34            # store slots (30)
WH0, WH1 = 5, 8             # warehouse slots (4)

# ---- data sheet capacities (first data row is always 4)
R0 = 4
ZJ1 = 3003   # 资金台帐 3000 rows
BZ1 = 503    # 保证金台账 500
CG1 = 3003   # 采购入库 3000
XS1 = 5003   # 销售出库 5000
DB1 = 1003   # 仓库调拨 1000
ZW1 = 10003  # 粘贴_账务明细 10000
YX1 = 3003   # 粘贴_营销活动 3000
FH1 = 5003   # 粘贴_服务费返还 5000

# ---- column letters
# 资金台帐
ZJc = dict(date='A', acct='B', cat='C', party='D', exp='E', store='F', memo='G', inc='H', out='I',
           peer='J', note='K', bal='L', tip='M', attr='N', ym='O', acct_type='P', peer_type='Q')
# 保证金台账
BZc = dict(date='A', store='B', kind='C', biz='D', amt='E', reason='F', memo='G', note='H', tip='I', ym='J', bal='K')
# 采购入库 (A..R pasted)
CGc = dict(date_raw='B', party='D', wh='E', name='I', qty_raw='N', price_raw='P', amt_raw='Q',
           date='S', ym='T', qty='U', amt='V', tip='W')
# 销售出库 (A..M pasted, N manual)
XSc = dict(party='B', date_raw='C', wh_raw='G', name='H', qty_raw='J', amt_raw='M', store_in='N',
           store='O', chan='P', wh='Q', date='R', ym='S', qty='T', amt='U', cost_u='V', cost='W', tip='X')
# 仓库调拨
DBc = dict(date='A', doc='B', name='C', qty='D', wh_out='E', wh_in='F', note='G', ym='H', tip='I')
# 粘贴_账务明细 (A..G pasted, H manual)
ZWc = dict(order='A', time_raw='B', inc='C', out='D', typ='E', remark='F', desc='G', store_in='H',
           store='I', time='J', ym='K', total='L', net='M', cat='N', pl='O', batch='P',
           by_fee='Q', by_back='R', by_claw='S', by_state='T', by_prob='U',
           batch_state='V', batch_prob='W', tip='X')
# 粘贴_营销活动 (A..L pasted, M manual)
YXc = dict(order='A', name='E', price='F', cost='G', settle_raw='H', batch='I', settle_time='K', remark='L',
           store_in='M', store='N', settle='O', coupon='P', due='Q', diff='R', verdict='S', batch_seq='T',
           bad_seq='U', batch_sum='V', batch_state='W', batch_prob='X')
# 粘贴_服务费返还 (A..L pasted, M manual)
FHc = dict(order='A', amt_raw='H', batch='I', settle_time='K', store_in='M', store='N', amt='O', orig='P',
           kind='Q', found='R', implied='S', batch_seq='T', claw_seq='U', batch_sum='V', batch_state='W',
           batch_prob='X')
# 店铺仓库
DPc = dict(name='A', plat='B', wh='C', status='D', open='E', close='F', note='G', acct='H', bal='I',
           dep_shop='J', dep_act='K', wh_name='M', wh_note='N', wh_cnt='O')


def rng(sheet_ref, c, r0, r1):
    """sheet_ref is the already-quoted prefix like "'资金台帐'!"."""
    return f"{sheet_ref}${c}${r0}:${c}${r1}"
