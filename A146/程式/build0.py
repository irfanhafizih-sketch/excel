import glob, json, subprocess, sys
RECALC = (sorted(glob.glob('/root/.claude/skills/synced/*/xlsx/scripts/recalc.py')) or ['recalc.py'])[0]     # 用 LibreOffice 重算、回报错误数的小程式


def recalc(path, timeout=1500):
    p = subprocess.run([sys.executable, RECALC, path, str(timeout)], capture_output=True, text=True)
    try:
        return json.loads(p.stdout)
    except ValueError:
        return {'raw': p.stdout[-1500:], 'err': p.stderr[-1500:]}
