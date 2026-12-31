"""找敏感字：words.py <文件或夹…>。xlsx 拆开每一个 XML 都查（隐藏表、批注、文件属性、公式、图表标题）"""
import os, re, sys, zipfile
BAD = '抖音 抖店 巨量 淘宝 天猫 淘系 京东 拼多多 快手 视频号 小红书 得物 唯品会 闲鱼 苏宁 美团 饿了么 微信 支付宝 阿里 速卖通 亚马逊 虾皮 顺丰 圆通 中通 申通 韵达 极兔 菜鸟 宝马 奔驰 奥迪 大众汽车 丰田 本田 日产 特斯拉 比亚迪 吉利 长城汽车 保时捷 蔚来 小鹏 理想汽车 小米 米其林 倍耐力 博世 布雷博'.split()
EN = r'(?<![A-Za-z])(douyin|tiktok|taobao|tmall|jd\.com|pinduoduo|pdd|kuaishou|amazon|fba|ebay|aliexpress|temu|shein|shopee|lazada|shopify|walmart|wechat|alipay|paypal|bmw|benz|audi|toyota|honda|tesla|byd|porsche|brembo|bbs|hre|enkei|ohlins|bilstein|kw|openpyxl|claude|anthropic|libreoffice)(?![A-Za-z])'
RX = re.compile('|'.join(map(re.escape, BAD)) + r'|1688(?=[\u4e00-\u9fff]|\.com)|' + EN, re.I); n = bad = 0
for a in sys.argv[1:]:
    for p in [a] if os.path.isfile(a) else [os.path.join(d, f) for d, _, fs in os.walk(a) for f in fs]:
        if p.endswith('.xlsx') and '~lock' not in p:
            n += 1
            with zipfile.ZipFile(p) as z:
                for m in z.namelist():
                    for h in {x.group(0) for x in RX.finditer(m + ' ' + z.read(m).decode('utf-8', 'ignore'))}:
                        bad += 1; print(os.path.basename(p), m, h)
print('查了', n, '个文件，敏感字', bad, '处'); sys.exit(bad > 0)
