import os, sys, datetime, pickle, time; sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import three, plant
B = os.environ.get('MD_TMP', '/tmp/md') + '/'
cuts = [datetime.date(2026 + (i + 1) // 12, (i + 1) % 12 + 1, 10) for i in range(12)]
names = [f'<definedName name="{n}">数据录入!${c}$4:${c}${three.LAST}</definedName>' for c, n in three.NAMES.items()]
names += [f'<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">差额明细!$B$8:$N${three.LR1}</definedName>', '<definedName name="_xlnm.Print_Area" localSheetId="0">余额核对!$A$1:$L$42</definedName>',
          '<definedName name="_xlnm.Print_Area" localSheetId="1">差额明细!$B$2:$N$60</definedName>', '<definedName name="_xlnm.Print_Titles" localSheetId="1">差额明细!$8:$8</definedName>',
          f'<definedName name="_xlnm.Print_Area" localSheetId="27">月度差额追查!$B$2:$K${27+len(three.PLAT)+57}</definedName>']
base = sys.argv[1]; out = sys.argv[2]; vals = pickle.load(open(sys.argv[3], 'rb')) if len(sys.argv) > 3 else None
t = time.time(); three.build(202601, cuts).save(B + 'out/new.xlsx'); plant.plant(base, B + 'out/new.xlsx', out, names, vals); print('做好', round(time.time() - t, 1))
