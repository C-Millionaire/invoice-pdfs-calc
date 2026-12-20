"""Drive the installed extension through its real menu and dialogs on the virtual screen. Usage: gui.py <pipe> <workdir>  (DISPLAY set)"""
import sys, subprocess as sp, time, os, shutil, glob
import uno
H=os.path.dirname(os.path.abspath(__file__)); W=sys.argv[2]; O=os.environ.get('SHOTS',W+'/..')+'/'
l=uno.getComponentContext(); r=l.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',l)
for _ in range(400):
    try: ctx=r.resolve(f'uno:pipe,name={sys.argv[1]};urp;StarOffice.ComponentContext'); break
    except Exception: time.sleep(.1)
desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
def x(*a): return sp.run(['xdotool',*a],capture_output=True,text=True).stdout.split()
def shot(n): sp.run(['import','-window','root',O+n+'.png'])
def until(f,what,t=25):
    end=time.time()+t
    while time.time()<end:
        v=f()
        if v: return v
        time.sleep(.1)
    shot('timeout'); sys.exit('FAIL timed out: '+what)
def focused(w):
    """Give a window the keyboard and wait until it has it."""
    def has():
        x('windowfocus',w); return x('getwindowfocus')==[w]
    until(has,'keyboard focus')
def dialogs(): return x('search','--onlyvisible','--name','^Invoice PDFs$')
fails=0
def ok(n,v,i=''):
    global fails; fails+=not v; print('ok  ' if v else 'FAIL',n,'' if v else i)
t=W+'/gui'; os.makedirs(t); shutil.copy(H+'/../../sheet-templates/freelancer-finance/dist/Freelancer-Finance-Tracker-SAMPLE.xlsx',t+'/My tracker.xlsx')
d=desk.loadComponentFromURL(uno.systemPathToFileUrl(t+'/My tracker.xlsx'),'_blank',0,()); S=d.Sheets; c=d.CurrentController
c.Frame.ContainerWindow.setPosSize(0,0,1280,860,15); c.Frame.activate(); c.setActiveSheet(S.getByName('Income')); c.select(S.getByName('Income').getCellByPosition(1,5))
def menu(n,pic=None):
    main=until(lambda:x('search','--onlyvisible','--name','My tracker'),'main window')[-1]; x('windowactivate','--sync',main); time.sleep(.3)
    for k in ['alt+t','Up','Right','Right']+['Down']*n: x('key',k); time.sleep(.25)
    if pic: shot(pic)
    x('key','Return')
def dialog(name,old=()):
    w=until(lambda:[q for q in dialogs() if q not in old],name)[-1]; focused(w); time.sleep(.5); shot(name); return w
menu(0,'menu'); dialog('first-run'); x('key','Return'); until(lambda:not dialogs(),'closing')
ok('first run adds the settings sheet and shows it',c.ActiveSheet.Name=='Invoice settings',S.ElementNames); shot('settings')
menu(0); dialog('pick'); x('key','Escape'); until(lambda:not dialogs(),'closing'); ok('cancel makes nothing',not os.path.exists(t+'/Invoices'))
c.setActiveSheet(S.getByName('Income')); c.select(S.getByName('Income').getCellRangeByPosition(1,5,1,6))
menu(0); w=dialog('pick-selected'); x('key','Return'); dialog('done',(w,)); x('key','Return'); until(lambda:not dialogs(),'closing')
got=sorted(os.path.basename(p) for p in glob.glob(t+'/Invoices/*')); ok('only the selected rows',len(got)==2 and got[0].startswith('INV-1002'),got)
menu(0); w=dialog('pick-rest'); x('key','Return'); dialog('done-all',(w,)); x('key','Return'); until(lambda:not dialogs(),'closing')
got=glob.glob(t+'/Invoices/*'); ok('a selection of finished rows or the rest',len(got) in (2,24),len(got))
c.select(S.getByName('Income').getCellByPosition(1,5)); menu(0); w=dialog('pick-rest2'); x('key','Return'); dialog('done-all2',(w,)); x('key','Return'); until(lambda:not dialogs(),'closing')
got=glob.glob(t+'/Invoices/*'); ok('the rest',len(got)==24,len(got))
menu(1); until(lambda:c.ActiveSheet.Name=='Invoice settings','settings command'); ok('settings command opens the sheet',True)
print('gui:',fails,'failed'); d.close(True); sys.exit(bool(fails))
