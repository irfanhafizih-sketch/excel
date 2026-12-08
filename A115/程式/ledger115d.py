"""Report book, hidden 底稿 sheets (part 4): 订单镜像 and 售电底稿.

订单镜像: 订单本 [2] 的订单汇总一格一格照抄：① 每个月一行（按订单本的月份；月序按录入本的开账日期算，所以两本的起始月份不一样也对得上），
  另算 A096 平台统计的栏位（尖、峰、平、谷＋深谷、充电量、电费、服务费、优惠、实收）；② 客户绑定（集团名称、往来单位、在往来底稿第几行）；
  ③ 充电枪；④ 每天的微信实收、手续费；⑤ 充电枪长表；设置（手续费率、微信的往来单位、起始月份）。
售电底稿: 跟 A096 售电登记一样的栏位（凭证、往来、利润表照用）：
  ① 平台授信：订单本客户长表的每一行（一个集团一个月）：借这个集团绑定的往来单位（记账科目，车队客户＝预收账款），贷主营业务收入—电费、
     服务费（优惠先冲服务费）；没绑定、往来单位找不到的借「待查」。收入记在那个月的月底。
  ② 微信：每个月一行，借微信支付的往来单位（微信小程序（财付通），应收账款）。
  ③ 微信手续费：每个月一行，借财务费用（收支类别「微信支付手续费」），贷微信支付的往来单位。
  ④ 没绑定的授信：每个月一行（集团名称不在绑定表的），借待查。
  ⑤ 录入本【售电登记】每一行（平台以外的售电），照抄它算好的分录。"""
from rbase115 import *
from order115 import (MC as OB_MC, DC as OB_DC, CLC as OB_CLC, GLC as OB_GLC, D0 as OB_D0)
from presets115 import WX_FEE_CAT


def _mon(d):
    return f'((YEAR({d})-YEAR(开账日期))*12+MONTH({d})-MONTH(开账日期)+1)'


# ===================================================================== 订单镜像
def build_obm(ws, r):
    ws['A1'] = ('订单镜像（隐藏）：订单本的订单汇总照抄（每个月、客户绑定、充电枪、每天的微信、充电枪长表）；月序按录入本的开账日期算')
    C = OBMc
    for k, _h in [(k, k) for k in OBM_MKEYS] + [(k, k) for k in OBM_BKEYS] + [(k, k) for k in OBM_GKEYS]:
        head(ws, 5, C[k], k, helper=True)
    for k in OBM_DKEYS:
        head(ws, 5, C['d_' + k], k, helper=True)
    for k in OBM_LKEYS:
        head(ws, 5, C['l_' + k], k, helper=True)
    O = lambda col_, row: r.ocell(OH, col_, row)
    G = lambda col_, row: r.ocell(OJ, col_, row)          # 平台基础资料（客户绑定、充电枪）
    # ---------------------------------------------------------------- ① 每个月
    for m in range(1, N_MON + 1):
        rr = D0 + m - 1
        orow = OB_D0 + m - 1
        c = lambda k: f'{C[k]}{rr}'
        f = {}
        for k in OBM_MIRROR:
            src = O(OB_MC[k], orow)
            f['o_' + k] = f'=IF(ISNUMBER({src}),{src},0)'
        md = c('o_md')
        f['me'] = f'=IF({md}>0,EOMONTH({md},0),0)'
        f['mi'] = f'=IF({md}>0,{_mon(md)},0)'
        f['ok'] = f'=IF(AND({c("o_has")}=1,{c("mi")}>=1,{c("mi")}<={N_MON}),1,0)'
        okx = lambda e: f'=IF({c("ok")}=0,0,{e})'
        f['kj'] = okx(c('o_kj'))
        f['kp'] = okx(f'{c("o_kj")}+{c("o_kp")}')                 # 峰（含尖）
        f['kf'] = okx(c('o_kf'))
        f['kv'] = okx(f'{c("o_kv")}+{c("o_kd")}')
        f['kwh'] = okx(c('o_kwh'))
        f['fee_e'] = okx(c('o_fe'))
        f['fee_s'] = okx(c('o_fs'))
        f['coupon'] = okx(c('o_disc'))
        f['dother'] = '=0'
        f['paid'] = okx(f'ROUND({c("o_amt")}-{c("o_disc")},2)')
        assert set(f) == set(OBM_MKEYS), set(OBM_MKEYS) ^ set(f)
        for k, v in f.items():
            helper(ws, rr, C[k], v, MONTH_CN if k == 'o_md' else DATE if k == 'me' else
                   KWH if k in ('kj', 'kp', 'kf', 'kv', 'kwh') or k.startswith('o_k') else
                   INT if k in ('mi', 'ok', 'o_has', 'o_ok', 'o_hr', 'o_hn', 'o_over', 'o_nall', 'o_nsx', 'o_nwx', 'o_other', 'o_ub_n',
                                'o_ug_n', 'o_oth_n', 'o_mins') else MONEY)
    for k in OBM_MKEYS:
        nm(f'obm_{k}', loc(ws.title, C[k], D0, D0 + N_MON - 1))
    # ---------------------------------------------------------------- ② 客户绑定
    for b in range(1, N_BIND + 1):
        rr = D0 + b - 1
        orow = OB0 + b - 1
        c = lambda k: f'{C[k]}{rr}'
        helper(ws, rr, C['bname'], f'=TRIM({G(OBc["bname"], orow)}&"")', None)
        helper(ws, rr, C['bunit'], f'=TRIM({G(OBc["bunit"], orow)}&"")', None)
        helper(ws, rr, C['bok'], f'=N({G(OBc["bok"], orow)})', INT)
        helper(ws, rr, C['bp'], f'=IF({c("bok")}=1,IFERROR(MATCH({esc(c("bunit"))},wlg_name,0),0),0)', INT)
    for k in OBM_BKEYS:
        nm(f'obm_{k}', loc(ws.title, C[k], D0, D0 + N_BIND - 1))
    # ---------------------------------------------------------------- ③ 充电枪
    for g in range(1, N_GUN + 1):
        rr = D0 + g - 1
        orow = OB0 + g - 1
        helper(ws, rr, C['gno'], f'=TRIM({G(OBc["gno"], orow)}&"")', None)
        helper(ws, rr, C['gname'], f'=TRIM({G(OBc["gname"], orow)}&"")', None)
        helper(ws, rr, C['gtype'], f'=TRIM({G(OBc["gtype"], orow)}&"")', None)
        helper(ws, rr, C['gkw'], f'=N({G(OBc["gkw"], orow)})', INT)
        helper(ws, rr, C['gok'], f'=N({G(OBc["gok"], orow)})', INT)
    for k in OBM_GKEYS:
        nm(f'obm_{k}', loc(ws.title, C[k], D0, D0 + N_GUN - 1))
    # ---------------------------------------------------------------- ④ 每天的微信
    for k_ in range(OB_ND):
        rr = D0 + k_
        orow = OB_D0 + k_
        dd = f'{C["d_d"]}{rr}'
        helper(ws, rr, C['d_d'], f'=N({O(OB_DC["d"], orow)})', DATE)
        for k in ('wx', 'nwx', 'fee'):
            helper(ws, rr, C['d_' + k], f'=N({O(OB_DC[k], orow)})', INT if k == 'nwx' else MONEY)
        helper(ws, rr, C['d_mi'], f'=IF({dd}>0,{_mon(dd)},0)', INT)
    for k in OBM_DKEYS:
        nm(f'obm_d_{k}', loc(ws.title, C['d_' + k], D0, D0 + OB_ND - 1))
    # ---------------------------------------------------------------- ⑤ 充电枪长表
    for k_ in range(1, N_GL + 1):
        rr = D0 + k_ - 1
        orow = OB_D0 + k_ - 1
        md = f'{C["l_md"]}{rr}'
        helper(ws, rr, C['l_gi'], f'=N({O(OB_GLC["gi"], orow)})', INT)
        helper(ws, rr, C['l_md'], f'=N({O(OB_GLC["md"], orow)})', MONTH_CN)
        helper(ws, rr, C['l_mi'], f'=IF({md}>0,{_mon(md)},0)', INT)
        for k in GMEAS:
            helper(ws, rr, C['l_' + k], f'=N({O(OB_GLC[k], orow)})', KWH if k == 'kwh' else INT if k in ('n', 'mins') else MONEY)
    for k in OBM_LKEYS:
        nm(f'obm_l_{k}', loc(ws.title, C['l_' + k], D0, D0 + N_GL - 1))
    # ---------------------------------------------------------------- 设置
    J = lambda row: r.ocell(OJ, 'B', row)
    items = [('obm_rate', f'=N({r.ocell(OJ, "B", 3)})', '0.0000%'),
             ('obm_wxunit', f'=TRIM({J(OSET["wxunit"])}&"")', None),
             ('obm_start', f'=N({J(OSET["start"])})', DATE),
             ('obm_wxp', '=IFERROR(MATCH(' + esc('obm_wxunit') + ',wlg_name,0),0)', INT),
             ('obm_feecat', f'=IFERROR(MATCH("{WX_FEE_CAT}",lbd_name,0),0)', INT),
             ('obm_clneed', f'=N({r.ocell(OH, OB_CLC["k"], 3)})', INT),
             ('obm_glneed', f'=N({r.ocell(OH, OB_GLC["k"], 3)})', INT),
             ('obm_last', f'=IFERROR(_xlfn.MAXIFS(obm_me,obm_o_has,1),0)', DATE)]
    for i, (name, f, fmt) in enumerate(items):
        helper(ws, 2 + i, C['_3'], name)
        helper(ws, 2 + i, C['_4'], f, fmt)
        nm(name, f"'{ws.title}'!${C['_4']}${2 + i}")


# ===================================================================== 售电底稿
def build_sdd(ws, r):
    ws['A1'] = ('售电底稿（隐藏）：① 平台授信（订单本客户长表一行）② 微信（每月）③ 微信手续费（每月）④ 没绑定的授信（每月）⑤ 录入本售电登记；'
                '栏位跟 A096 售电登记一样（科目键、月序、金额三组分录）')
    C = SDDc
    for k in SDD_KEYS:
        head(ws, 5, C[k], k, helper=True)
    chk = SYS['chk'] * 1000
    rev = SYS['rev'] * 1000
    fin = SYS['fin'] * 1000
    E5_ = 100000

    def common(f, c, idx, has_party=True):
        """keys every row works out the same way from order / fee_e / fee_s / p_i / mi / ok"""
        ok = c('ok')
        f['disc'] = f'=ROUND({c("fee_e")}+{c("fee_s")}-{c("order")},2)'
        f['as_'] = f'=IF({ok}=1,MAX(0,ROUND({c("fee_s")}-{c("disc")},2)),0)'
        f['ae'] = f'=IF({ok}=1,ROUND({c("order")}-{c("as_")},2),0)'
        f['du'] = f'=IF({ok}=1,EOMONTH({c("md")},0),0)'
        f['sk'] = f'=IF({ok}=1,{c("du")}*{E5_}+{SK_OFF["sd"] + idx},0)'
        f['pk'] = f'=IF({ok}=1,{c("p_i")}*1000+{c("mi")},0)'
        f['bk'] = '=0'
        f['bnow'] = '=""'
        f['vk'] = f'=IF({ok}=1,{c("mi")}*{E5_}+{idx},0)'
        for s_ in SD_SLOTS:
            f[f'm{s_}'] = f'=IF({ok}=1,{c("mi")},0)'
        f['rv'] = f'={c("ae")}+{c("as_")}'

    def acct(c):
        p = c('p_i')
        return f'IF({p}>0,N(INDEX(wlg_kmi,{p}))*1000+{p},{chk})'

    def grp(c):
        p = c('p_i')
        return f'IF(AND({c("ok")}=1,{p}>0),IF(N(INDEX(wlg_kg,{p}))>0,N(INDEX(wlg_kg,{p}))*1000+{p},0),0)'

    def sale_slots(f, c):
        ok = c('ok')
        f['k1'] = f'=IF({ok}=1,{acct(c)},0)'
        f['k2'] = f'=IF({ok}=1,{rev + 1},0)'
        f['k3'] = f'=IF({ok}=1,{rev + 2},0)'
        f['v1'] = f'=IF({ok}=1,{c("order")},0)'
        f['v2'] = f'=-{c("ae")}'
        f['v3'] = f'=-{c("as_")}'
        f['wk'] = '=' + grp(c)
        f['wfee'] = '=0'
        f['ck'] = '=0'
        f['amt'] = '=0'

    def put_row(rr, f):
        assert set(f) == set(SDD_KEYS), (rr, set(SDD_KEYS) ^ set(f))
        for k, v in f.items():
            fmt = (None if k in ('bname', 'party', 'period', 'memo', 'bnow') else MONTH_CN if k == 'md' else DATE if k == 'du' else
                   KWH if k.startswith('kwh') else INT if k in ('src', 'b', 'mr', 'mi', 'p_i', 'ok', 'n_sx', 'n_wx', 'm1', 'm2', 'm3') else
                   '0' if k in ('sk', 'pk', 'bk', 'vk', 'k1', 'k2', 'k3', 'wk', 'ck') else MONEY)
            helper(ws, rr, C[k], v, fmt)
    ym_txt = lambda c: f'YEAR({c("md")})&"年"&MONTH({c("md")})&"月"'
    # ---------------------------------------------------------------- ① 平台授信
    for k_ in range(1, N_CL + 1):
        rr = SD_P0 + k_ - 1
        idx = rr - D0 + 1
        orow = OB_D0 + k_ - 1
        c = lambda k: f'{C[k]}{rr}'
        O = lambda k: f'N({r.ocell(OH, OB_CLC[k], orow)})'
        b = c('b')
        f = {'src': 1, 'b': f'={O("b")}', 'bname': f'=IF({b}=0,"",{r.ocell(OH, OB_CLC["name"], orow)}&"")',
             'md': f'=IF({b}=0,0,{O("md")})'}
        for k in ('n_sx', 'n_wx', 'amt_wx', 'kwh_wx', 'fs_wx', 'paid_wx', 'kwh_sx', 'fs_sx'):
            f[k] = f'={O(k)}'
        f['kwh'] = f'={c("kwh_sx")}'
        f['order'] = f'=ROUND({O("amt_sx")}-{O("disc_sx")},2)'
        f['fee_e'] = f'={O("fe_sx")}'
        f['fee_s'] = f'={c("fs_sx")}'
        f['mr'] = f'=IF({b}=0,0,{_mon(c("md"))})'
        f['mi'] = f'=IF({c("ok")}=1,{c("mr")},0)'
        f['p_i'] = f'=IF(AND({b}>=1,{b}<={N_BIND}),N(INDEX(obm_bp,MAX(1,{b}))),0)'
        f['ok'] = f'=IF(AND({b}>0,{b}<={N_BIND},{c("mr")}>=1,{c("mr")}<={N_MON},OR({c("n_sx")}>0,ABS({c("order")})>0.005)),1,0)'
        f['party'] = f'=IF({b}=0,"",IF({c("p_i")}>0,INDEX(wlg_name,MAX(1,{c("p_i")}))&"","待查（"&{c("bname")}&"）"))'
        f['period'] = f'=IF({b}=0,"",{ym_txt(c)}&"平台授信订单")'
        f['memo'] = f'=IF({c("ok")}=0,"","平台售电 "&{c("party")}&" "&{ym_txt(c)}&"授信（"&{c("bname")}&"）")'
        common(f, c, idx)
        sale_slots(f, c)
        put_row(rr, f)
    # ---------------------------------------------------------------- ② 微信、③ 手续费、④ 没绑定的授信（订单本每个月一行）
    for i in range(1, N_MON + 1):
        mrow = D0 + i - 1
        M = lambda k: f"'{OBM}'!${OBMc[k]}${mrow}"
        for base, src in ((SD_W0, 2), (SD_F0, 3), (SD_U0, 4)):
            rr = base + i - 1
            idx = rr - D0 + 1
            c = lambda k: f'{C[k]}{rr}'
            f = {'src': src, 'b': '=0', 'bname': '=""', 'md': f'={M("o_md")}', 'mr': f'={M("mi")}', 'mi': f'=IF({c("ok")}=1,{c("mr")},0)',
                 'n_sx': '=0', 'n_wx': '=0', 'amt_wx': '=0', 'kwh_wx': '=0', 'fs_wx': '=0', 'paid_wx': '=0', 'kwh_sx': '=0', 'fs_sx': '=0'}
            mok = M('ok')
            if src == 2:
                f['p_i'] = '=obm_wxp'
                f['order'] = f'=ROUND({M("o_paid_wx")},2)'
                f['fee_e'] = f'={M("o_fe_wx")}'
                f['fee_s'] = f'={M("o_fs_wx")}'
                f['kwh'] = f'={M("o_kwh_wx")}'
                f['ok'] = f'=IF(AND({mok}=1,ABS({c("order")})>0.005),1,0)'
                f['party'] = f'=IF({c("p_i")}>0,INDEX(wlg_name,{c("p_i")})&"","待查（"&obm_wxunit&"）")'
                f['period'] = f'=IF({c("md")}=0,"",{ym_txt(c)}&"平台微信订单")'
                f['memo'] = f'=IF({c("ok")}=0,"","平台售电 "&{c("party")}&" "&{ym_txt(c)}&"微信订单")'
                common(f, c, idx)
                sale_slots(f, c)
            elif src == 3:
                f['p_i'] = '=obm_wxp'
                f['order'] = '=0'
                f['fee_e'] = '=0'
                f['fee_s'] = '=0'
                f['kwh'] = '=0'
                fee = M('o_fee')
                f['ok'] = f'=IF(AND({mok}=1,ABS({fee})>0.005),1,0)'
                f['party'] = f'=IF({c("p_i")}>0,INDEX(wlg_name,{c("p_i")})&"","待查（"&obm_wxunit&"）")'
                f['period'] = f'=IF({c("md")}=0,"",{ym_txt(c)}&"微信支付手续费")'
                f['memo'] = f'=IF({c("ok")}=0,"","微信支付手续费 "&{ym_txt(c)}&"（按 "&TEXT(obm_rate,"0.00%")&"）")'
                common(f, c, idx)
                ok = c('ok')
                f['as_'] = '=0'
                f['ae'] = '=0'
                f['disc'] = '=0'
                f['k1'] = f'=IF({ok}=1,{acct(c)},0)'
                f['k2'] = f'=IF({ok}=1,{fin}+IF(obm_feecat>0,{AUX_CAT0}+obm_feecat,0),0)'
                f['k3'] = '=0'
                f['v1'] = f'=IF({ok}=1,-ROUND({fee},2),0)'
                f['v2'] = f'=IF({ok}=1,ROUND({fee},2),0)'
                f['v3'] = '=0'
                f['m3'] = '=0'
                f['wk'] = '=' + grp(c)
                f['wfee'] = f'=IF({ok}=1,ROUND({fee},2),0)'
                f['ck'] = f'=IF(AND({ok}=1,obm_feecat>0),obm_feecat*1000+{c("mi")},0)'
                f['amt'] = f'={c("wfee")}'
            else:
                # 没绑定的授信（含没有集团名称的授信）＋别的支付方式（全部－授信－微信）
                oth = lambda k: f'({M("o_" + k)}-{M("o_" + k + "_sx")}-{M("o_" + k + "_wx")})'
                f['p_i'] = '=0'
                f['order'] = f'=ROUND({M("o_ub_amt")}-{M("o_ub_disc")}+{oth("amt")}-{oth("disc")},2)'
                f['fee_e'] = f'=ROUND({M("o_ub_fe")}+{oth("fe")},2)'
                f['fee_s'] = f'=ROUND({M("o_ub_fs")}+{oth("fs")},2)'
                f['kwh'] = f'=ROUND({M("o_ub_kwh")}+{oth("kwh")},4)'
                f['n_sx'] = f'={M("o_ub_n")}+{M("o_oth_n")}'
                f['ok'] = f'=IF(AND({mok}=1,OR({c("n_sx")}>0,ABS({c("order")})>0.005)),1,0)'
                f['party'] = '="待查（没绑定往来单位的集团、别的支付方式）"'
                f['period'] = f'=IF({c("md")}=0,"",{ym_txt(c)}&"平台订单（没绑定的集团、别的支付方式）")'
                f['memo'] = f'=IF({c("ok")}=0,"","平台售电 待查（没绑定的集团、别的支付方式） "&{ym_txt(c)})'
                common(f, c, idx)
                sale_slots(f, c)
            put_row(rr, f)
    # ---------------------------------------------------------------- ⑤ 录入本的售电登记
    for j in range(1, N_SD + 1):
        rr = SD_M0 + j - 1
        er = R0 + j - 1
        idx = rr - D0 + 1
        c = lambda k: f'{C[k]}{rr}'
        E = lambda k: r.cell(SD, SDc[k], er)
        ok = c('ok')
        f = {'src': 5, 'b': '=0', 'bname': '=""', 'md': f'=IF({ok}=1,DATE(YEAR({c("du")}),MONTH({c("du")}),1),0)',
             'party': f'={E("party")}&""', 'period': f'={E("period")}&""',
             'memo': f'=IF({ok}=0,"","售电 "&TRIM({c("party")})&" "&TRIM({c("period")}))',
             'kwh': f'=N({E("kwh")})', 'order': f'=N({E("order")})', 'fee_e': f'=N({E("fee_e")})', 'fee_s': f'=N({E("fee_s")})',
             'disc': f'=N({E("disc")})', 'ae': f'=N({E("ae")})', 'as_': f'=N({E("as_")})',
             'bnow': f'=IF(ISNUMBER({E("bnow")}),{E("bnow")},"")', 'du': f'=N({E("du")})', 'mi': f'=N({E("mi")})', 'mr': f'=N({E("mi")})',
             'p_i': f'=N({E("p_i")})', 'ok': f'=N({E("ok")})',
             'sk': f'=IF({ok}=1,{c("du")}*{E5_}+{SK_OFF["sd"] + idx},0)', 'pk': f'=N({E("pk")})',
             'bk': f'=IF(AND({ok}=1,ISNUMBER({c("bnow")})),{c("sk")},0)', 'vk': f'=IF({ok}=1,{c("mi")}*{E5_}+{idx},0)',
             'wfee': '=0', 'ck': '=0', 'amt': '=0', 'rv': f'={c("ae")}+{c("as_")}', 'n_sx': '=0', 'n_wx': '=0', 'amt_wx': '=0', 'kwh_wx': '=0', 'fs_wx': '=0',
             'paid_wx': '=0', 'kwh_sx': '=0', 'fs_sx': '=0'}
        for s_ in SD_SLOTS:
            for x in ('k', 'm', 'v'):
                f[f'{x}{s_}'] = f'=N({E(x + s_)})'
        f['wk'] = f'=N({E("wk")})'
        put_row(rr, f)
    for k in SDD_KEYS:
        nm(f'sdd_{k}', loc(ws.title, C[k], D0, SDD1))
    ROWS['sdd'] = dict(p0=SD_P0, w0=SD_W0, f0=SD_F0, u0=SD_U0, m0=SD_M0, r1=SDD1)
