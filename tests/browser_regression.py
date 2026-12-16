"""Offline Chromium DOM regression; Google Apps Script/FullCalendar/Swal mocked."""
from pathlib import Path
from playwright.sync_api import sync_playwright
from bs4 import BeautifulSoup
import re, json
ROOT=Path(__file__).resolve().parent.parent
stub=r'''
window.calls=[];window.calendarOptions=null;window.alerts=[];window.nextChoice=null;window.ageState={hasSaved:false,status:'default',age:'中高年級',savedAge:null};
window.Swal={fire(...args){const o=args[0];alerts.push(o);if(o&&typeof o==='object'&&o.html&&o.html.includes('calendar-container')){document.getElementById('mockCalendar')?.remove();const el=document.createElement('div');el.id='mockCalendar';el.innerHTML=o.html;document.body.append(el);o.didOpen?.();}if(o&&o.title==='確認更新程序表'&&window.nextChoice){const result=window.nextChoice;window.nextChoice=null;return Promise.resolve(result);}return Promise.resolve({isConfirmed:true});},close(){},showLoading(){}};
window.FullCalendar={Calendar:class{constructor(el,opts){window.calendarOptions=opts;}render(){}}};
window.bootstrap={Modal:class{show(){}}};
window.open=(...args)=>{calls.push(['window.open',...args]);return {close(){}}};
window.mockOrders=[
{id:'MS20260001',year:'2026',isOneHour:true,plan:'1小時方案',unit:'甲國小',time:'9:00-12:00',isoDate:'2026-12-21',isCancelled:false},
{id:'MS20260002',year:'2026',isOneHour:false,plan:'2小時方案',unit:'乙大學',time:'14:00-17:00',isoDate:'2026-12-21',isCancelled:false},
{id:'MS20260003',year:'2026',isOneHour:true,plan:'1小時方案',unit:'丙國小',time:'14:00-17:00',isoDate:'2026-12-22',isCancelled:true},
{id:'MS20260004',year:'2026',isOneHour:false,plan:'3小時方案',unit:'丁大學',time:'9:00-12:00',isoDate:'2026-12-23',isCancelled:false}];
window.mockInitial={orders:mockOrders,staff:{lecturer:['未定（無）','講師甲'],guide:['未定（無）','導覽甲'],facilitator:['未定（無）','引導甲']},stats:{lecturer:'',guide:'',facilitator:''},serverYear:'2026',lecturerSchedule:[]};
window.makeDetail=id=>({isCancelled:mockOrders.find(x=>x.id===id).isCancelled,applicant:{unit:'測試單位',date:'2026/12/21',time:'9:00-12:00',count:20,leader:'領隊',contact:'聯絡人',phone:'02',email:'x@example.invalid',applyTime:'2026/12/01',plan:mockOrders.find(x=>x.id===id).plan,isOneHour:mockOrders.find(x=>x.id===id).isOneHour,course:'測試',note:'申請人備註',ageGroup:'7-10歲'},work:{lecturers:['講師甲','',''],guides:['導覽甲','',''],facilitators:['引導甲','',''],promo:'文宣',checked:true,note:'備註',ageLevelConfig:ageState.age,scheduleAgeState:{...ageState}}});
window.scheduleMock={success:true,info:{unit:'測試單位',date:'2026/12/21',plan:'1小時方案／低年級',count:20,isOneHour:true,ageLevelConfig:'低年級',scheduleAgeState:{status:'mismatch',age:'低年級',savedAge:'中高年級',hasSaved:true},scheduleNote:'*含學習單闖關約60分鐘'},staff:{lecturers:[],guides:['導覽甲'],facilitators:['引導甲']},schedule:[{startTime:'09:50',duration:10,content:'集合',staff:'引導甲',location:'1樓'},{startTime:'10:00',duration:50,content:'導覽',staff:'導覽甲',location:'2樓'}]};
function mockRunner(success=()=>{},failure=()=>{}){return new Proxy({}, {get(_,name){if(name==='withSuccessHandler')return f=>mockRunner(f,failure);if(name==='withFailureHandler')return f=>mockRunner(success,f);return(...args)=>{calls.push([name,...args]);try{let out;switch(name){case 'syncAndSortOrdersAPI':out={success:true,message:'同步完成'};break;case 'getInitialDataAPI':out=mockInitial;break;case 'getOrderDataAPI':out=makeDetail(args[0]);break;case 'getSchooltripScheduleStateAPI':out={...ageState};break;case 'saveOrderDataAPI':if(args[0].ageLevelConfig){ageState={hasSaved:args[0].scheduleAgeAction==='keep',status:args[0].scheduleAgeAction==='keep'?'match':'default',age:args[0].ageLevelConfig,savedAge:args[0].scheduleAgeAction==='keep'?args[0].ageLevelConfig:null};}out={success:true,message:'儲存成功',newStats:mockInitial.stats,scheduleAgeState:args[0].ageLevelConfig?{...ageState}:null};break;case 'setOrderCancellationAPI':mockOrders.find(x=>x.id===args[0]).isCancelled=args[1];out={success:true,message:'更新成功',isCancelled:args[1]};break;case 'getScriptUrl':out='https://example.invalid/exec';break;case 'runBackendActionAPI':out='完成';break;case 'getScheduleEditorDataAPI':out=scheduleMock;break;case 'getCurrentSelectedOrderAPI':out='MS20260001';break;case 'saveScheduleEditorDataAPI':out={success:true};break;default:out={};}success(out);}catch(e){failure(e);throw e;}};}})};
window.google={script:{get run(){return mockRunner()}}};
'''
def prepare(name):
    raw=(ROOT/name).read_text(encoding='utf8');raw=re.sub(r'<\?!=.*?\?>','"MS20260001"',raw,flags=re.S)
    soup=BeautifulSoup(raw,'html.parser')
    for script in soup.find_all('script',src=True):script.decompose()
    for link in soup.find_all('link'):link.decompose()
    for img in soup.find_all('img'):
        if not img.get('src','').startswith('data:'):img['src']='data:,'
    js=soup.new_tag('script');js.string=stub;soup.head.append(js)
    return str(soup)
def check(cond,msg):
    assert cond,msg
    print('PASS',msg)
with sync_playwright() as p:
    browser=p.chromium.launch(executable_path='/usr/bin/chromium',headless=True,args=['--no-sandbox','--disable-dev-shm-usage'])
    for name,expected in [('index.html',['MS20260002','MS20260004']),('index_schooltrip.html',['MS20260001','MS20260003'])]:
        page=browser.new_page(); errors=[];page.on('pageerror',lambda e:errors.append(str(e)));page.set_content(prepare(name),wait_until='load')
        options=lambda:page.eval_on_selector_all('#orderSelect option','els=>els.map(e=>e.value).filter(Boolean)')
        check(options()==expected,name+' initial dropdown filter')
        page.evaluate('openCalendarModal()'); cal=page.evaluate('calendarOptions.events')
        check([e['extendedProps']['orderId'] for e in cal]==[x for x in expected if x!='MS20260003'],name+' calendar filter excludes cancelled')
        check(page.evaluate('calendarOptions.views.dayGridMonth.displayEventTime===false && calendarOptions.views.listMonth.displayEventEnd===true'),name+' preserves month/list time formatting')
        page.evaluate('calendarOptions.eventClick({event:calendarOptions.events[0]})')
        check(page.locator('#info_note').input_value()=='申請人備註',name+' calendar opens correct detail and shows note')
        if name=='index.html':
            page.locator('#toggleOneHour').click();check(options()==['MS20260001','MS20260002','MS20260003','MS20260004'],'main toggle shows all')
            page.select_option('#orderSelect','MS20260001');check(page.locator('#config_ageLevel').input_value()=='中高年級','main toggled 1h age read')
            page.locator('#toggleOneHour').click();check(options()==expected and page.locator('#mainContent').evaluate("el=>el.classList.contains('hidden')"),'main hides 1h and clears its selected details')
            page.select_option('#orderSelect','MS20260002');page.evaluate('saveData()');form=page.evaluate("calls.filter(c=>c[0]==='saveOrderDataAPI').at(-1)[1]")
            check('lecturers' in form and 'ageLevelConfig' not in form,'main saves general lecture roles, not AD')
        else:
            check(page.locator('#lecturer_0').count()==0,'schooltrip lecturer controls removed')
            check(page.locator('#config_ageLevel').input_value()=='中高年級','schooltrip age configuration retained')
            page.evaluate('saveData()');form=page.evaluate("calls.filter(c=>c[0]==='saveOrderDataAPI').at(-1)[1]")
            check('lecturers' not in form and form['ageLevelConfig']=='中高年級','schooltrip saves only guide/facilitator and AD')
            check(page.locator('#sidebar_lecturer_schedule').count()==0,'V1.0.3 lecturer rotation sidebar remains removed')
            check(page.locator('img[alt*="到館一小時方案"]').count()==1,'schooltrip logo retained')
            page.evaluate("ageState={hasSaved:true,status:'match',age:'中高年級',savedAge:'中高年級'}")
            page.select_option('#config_ageLevel','低年級')
            before=page.evaluate("calls.filter(c=>c[0]==='window.open'||c[0]==='runBackendActionAPI').length")
            page.evaluate("openScheduleEditor();runAction('sendPDF')")
            check(page.evaluate("calls.filter(c=>c[0]==='window.open'||c[0]==='runBackendActionAPI').length")==before,'unsaved age blocks schedule and PDF')
            before=page.evaluate("calls.filter(c=>c[0]==='saveOrderDataAPI').length")
            page.evaluate("nextChoice={isDismissed:true};saveData()")
            page.wait_for_timeout(40)
            check(page.evaluate("calls.filter(c=>c[0]==='saveOrderDataAPI').length")==before,'cancel age dialog performs no write')
            page.evaluate("nextChoice={isDenied:true};saveData()")
            page.wait_for_timeout(40)
            check(page.evaluate("calls.filter(c=>c[0]==='saveOrderDataAPI').at(-1)[1].scheduleAgeAction")=='keep','explicit keep passed to backend after fresh query')
            page.select_option('#config_ageLevel','中高年級')
            page.evaluate("nextChoice={isConfirmed:true};saveData()")
            page.wait_for_timeout(40)
            check(page.evaluate("calls.filter(c=>c[0]==='saveOrderDataAPI').at(-1)[1].scheduleAgeAction")=='reset','explicit regenerate passed to backend')
            page.select_option('#orderSelect','MS20260003');page.evaluate('toggleCancelStatus()');check(page.evaluate("calls.some(c=>c[0]==='setOrderCancellationAPI'&&c[1]==='MS20260003'&&c[2]===false)"),'schooltrip cancelled order can restore')
        page.evaluate('openScheduleEditor()');check(page.evaluate("calls.some(c=>c[0]==='window.open'&&c[1].includes('page=schedule&orderId='))"),name+' opens schedule with explicit ID')
        page.evaluate("runAction('sendPDF')");page.wait_for_timeout(50);check(page.evaluate("calls.some(c=>c[0]==='runBackendActionAPI'&&c[1]==='sendPDF')"),name+' sends proper action')
        check(not errors,name+' no browser JS exceptions')
        page.close()
    page=browser.new_page();errors=[];page.on('pageerror',lambda e:errors.append(str(e)));page.set_content(prepare('schedule.html'),wait_until='load')
    check(page.locator('#paperTitle').inner_text().find('1 小時方案')>=0,'schedule one-hour title renders')
    check(page.locator('#schooltripNote').inner_text()=='*含學習單闖關約60分鐘','schedule note renders')
    check(page.locator('#previewBody tr').count()==2,'schedule rows display')
    check(page.locator('#staffTags').inner_text().find('講座')==-1,'schedule shows no lecturer quick tag for 1h')
    check(page.evaluate("alerts.some(a=>a&&a.title==='程序表年齡層待確認')"),'editor displays mismatch warning')
    page.evaluate('saveSchedule()');page.wait_for_timeout(100)
    check(page.evaluate("calls.some(c=>c[0]==='saveScheduleEditorDataAPI'&&c[3]==='低年級'&&c[4]===true)"),'editor passes age and explicit review confirmation')
    check(not errors,'schedule no browser JS exceptions')
    browser.close()
