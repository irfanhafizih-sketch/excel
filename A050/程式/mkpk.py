import sys,time; sys.path.insert(0,__import__('os').path.dirname(__import__('os').path.abspath(__file__)))
from xl import load_old
t=time.time(); load_old(sys.argv[1]); a=time.time(); load_old(sys.argv[1]); print(sys.argv[1],'parse+dump',round(a-t,1),'pickle load',round(time.time()-a,1))
