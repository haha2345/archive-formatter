#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
期末归档材料自动整改工具 - Web GUI 界面
两步流程：1.读取过程性考核→配置分项小数 2.选支撑材料→整改
"""

import http.server
import json
import os
import sys
import webbrowser
import threading
import tempfile
import shutil
import re

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from archive_formatter import process, parse_assessment, ATTENDANCE_MAP_DEFAULT

PORT = 8899
UPLOAD_DIR = tempfile.mkdtemp(prefix='archive_fmt_')

HTML_PAGE = '''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>期末归档材料自动整改工具</title>
<style>
*{margin:0;padding:0;box-sizing:border-box}
body{font-family:-apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei",sans-serif;background:linear-gradient(135deg,#0f0c29,#302b63,#24243e);min-height:100vh;display:flex;align-items:center;justify-content:center;padding:20px}
.container{background:rgba(255,255,255,.06);backdrop-filter:blur(20px);border:1px solid rgba(255,255,255,.1);border-radius:20px;padding:32px;width:100%;max-width:660px;box-shadow:0 20px 60px rgba(0,0,0,.4)}
h1{color:#fff;font-size:21px;text-align:center;margin-bottom:4px}
.subtitle{color:rgba(255,255,255,.5);text-align:center;font-size:12px;margin-bottom:20px}
.step{display:none}.step.active{display:block}
.step-indicator{display:flex;gap:8px;margin-bottom:20px;justify-content:center}
.step-dot{width:28px;height:28px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:13px;font-weight:600;border:2px solid rgba(255,255,255,.2);color:rgba(255,255,255,.4);transition:.3s}
.step-dot.active{border-color:#6c63ff;color:#fff;background:rgba(108,99,255,.3)}
.step-dot.done{border-color:#4CAF50;color:#fff;background:rgba(76,175,80,.3)}
.file-group{margin-bottom:14px}
.file-group label{display:block;color:rgba(255,255,255,.8);font-size:13px;margin-bottom:5px;font-weight:500}
.file-wrap{position:relative;border:2px dashed rgba(255,255,255,.2);border-radius:10px;padding:14px;text-align:center;cursor:pointer;transition:.3s;background:rgba(255,255,255,.03)}
.file-wrap:hover{border-color:#6c63ff;background:rgba(108,99,255,.05)}
.file-wrap.has-file{border-color:#4CAF50;background:rgba(76,175,80,.08)}
.file-wrap input[type=file]{position:absolute;top:0;left:0;width:100%;height:100%;opacity:0;cursor:pointer}
.file-wrap .fi{font-size:22px;margin-bottom:2px}
.file-wrap .ft{color:rgba(255,255,255,.5);font-size:12px}
.file-wrap .fn{color:#4CAF50;font-size:12px;font-weight:500;word-break:break-all}
.section-title{color:rgba(255,255,255,.6);font-size:11px;margin:14px 0 8px;text-transform:uppercase;letter-spacing:1px}
.pr{display:flex;align-items:center;gap:10px;margin-bottom:6px;padding:8px 12px;background:rgba(255,255,255,.04);border-radius:8px}
.pr label{color:rgba(255,255,255,.8);font-size:13px;white-space:nowrap;min-width:60px}
.pr input[type=number],.pr input[type=text],.pr select{padding:4px 7px;border:1px solid rgba(255,255,255,.2);border-radius:5px;background:rgba(255,255,255,.08);color:#fff;font-size:13px}
.pr input[type=number]{width:48px;text-align:center}
.pr input[type=text]{width:48px;text-align:center}
.pr select{min-width:55px}
.pr select option{background:#302b63;color:#fff}
.pr .hint{color:rgba(255,255,255,.35);font-size:11px}
.sym-grid{display:grid;grid-template-columns:1fr 1fr 1fr;gap:5px}
.sym-item{display:flex;align-items:center;gap:5px;padding:7px 8px;background:rgba(255,255,255,.04);border-radius:7px}
.sym-item label{color:rgba(255,255,255,.7);font-size:12px;min-width:28px}
.sym-item select,.sym-item input[type=text]{flex:1;padding:3px 5px;border:1px solid rgba(255,255,255,.2);border-radius:4px;background:rgba(255,255,255,.08);color:#fff;font-size:13px;text-align:center;max-width:52px}
.sym-item select option{background:#302b63}
.dec-grid{display:grid;grid-template-columns:1fr 1fr;gap:5px}
.dec-item{display:flex;align-items:center;gap:6px;padding:7px 10px;background:rgba(255,255,255,.04);border-radius:7px}
.dec-item .name{color:rgba(255,255,255,.7);font-size:12px;flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.dec-item input{width:42px;padding:3px;border:1px solid rgba(255,255,255,.2);border-radius:4px;background:rgba(255,255,255,.1);color:#fff;font-size:13px;text-align:center}
.btn{width:100%;padding:11px;border:none;border-radius:10px;font-size:14px;font-weight:600;cursor:pointer;transition:.3s;display:flex;align-items:center;justify-content:center;gap:8px;margin-top:12px}
.btn-primary{background:linear-gradient(135deg,#6c63ff,#4834d4);color:#fff}
.btn-primary:hover{transform:translateY(-2px);box-shadow:0 8px 24px rgba(108,99,255,.4)}
.btn-primary:disabled{opacity:.5;cursor:not-allowed;transform:none;box-shadow:none}
.btn-secondary{background:rgba(255,255,255,.1);color:rgba(255,255,255,.7);border:1px solid rgba(255,255,255,.15)}
.btn-secondary:hover{background:rgba(255,255,255,.15)}
.log-area{margin-top:14px;background:rgba(0,0,0,.3);border-radius:8px;padding:10px;max-height:140px;overflow-y:auto;display:none}
.log-area.show{display:block}
.log-line{color:#b2ff59;font-family:"SF Mono","Consolas",monospace;font-size:11px;line-height:1.5;white-space:pre-wrap;word-break:break-all}
.log-line.error{color:#ff5252}
.result-box{margin-top:10px;padding:10px;background:rgba(76,175,80,.1);border:1px solid rgba(76,175,80,.3);border-radius:8px;display:none}
.result-box.show{display:block}
.result-box p{color:#4CAF50;font-size:13px}
.result-box .path{color:rgba(255,255,255,.5);font-size:11px;margin-top:2px;word-break:break-all}
.spinner{width:15px;height:15px;border:2px solid rgba(255,255,255,.3);border-top:2px solid #fff;border-radius:50%;animation:spin .8s linear infinite;display:none}
@keyframes spin{to{transform:rotate(360deg)}}
.info-bar{padding:8px 12px;background:rgba(108,99,255,.1);border:1px solid rgba(108,99,255,.2);border-radius:8px;color:rgba(255,255,255,.7);font-size:12px;margin-bottom:12px}
</style>
</head>
<body>
<div class="container">
    <h1>📋 期末归档材料自动整改工具</h1>
    <p class="subtitle">过程性考核 + 支撑材料 → 合并输出</p>

    <div class="step-indicator">
        <div class="step-dot active" id="dot1">1</div>
        <div class="step-dot" id="dot2">2</div>
    </div>

    <!-- Step 1: 读取过程性考核 -->
    <div class="step active" id="step1">
        <div class="file-group">
            <label>过程性考核文件 (.xls)</label>
            <div class="file-wrap" id="aw">
                <input type="file" id="af" accept=".xls" onchange="onFC(this,'aw','an')">
                <div class="fi">📄</div>
                <div class="ft" id="an">点击或拖拽选择</div>
            </div>
        </div>
        <button class="btn btn-primary" id="parseBtn" onclick="parseFile()">
            <div class="spinner" id="parseSp"></div>
            <span id="parseTxt">📖 读取文件</span>
        </button>
    </div>

    <!-- Step 2: 配置参数 & 整改 -->
    <div class="step" id="step2">
        <div class="info-bar" id="parseInfo"></div>

        <div class="file-group">
            <label>支撑材料文件 (.xlsx)</label>
            <div class="file-wrap" id="sw">
                <input type="file" id="sf" accept=".xlsx" onchange="onFC(this,'sw','sn')">
                <div class="fi">📄</div>
                <div class="ft" id="sn">点击或拖拽选择</div>
            </div>
        </div>

        <div class="section-title">各分项小数位数</div>
        <div class="dec-grid" id="decGrid"></div>

        <div class="section-title">日期格式</div>
        <div class="pr">
            <label>考勤日期</label>
            <select id="dateFmt">
                <option value="MM.dd" selected>MM.dd（如01.08）</option>
                <option value="MM/dd">MM/dd（如01/08）</option>
                <option value="MM-dd">MM-dd（如01-08）</option>
                <option value="M.d">M.d（如1.8）</option>
            </select>
        </div>

        <div class="section-title">出勤符号</div>
        <div class="sym-grid">
            <div class="sym-item"><label>病假</label>
                <select id="ss" onchange="onSS(this,'ssc')"><option value="○" selected>○</option><option value="△">△</option><option value="√">√</option><option value="×">×</option><option value="◇">◇</option><option value="☆">☆</option><option value="c">自定义</option></select>
                <input type="text" id="ssc" maxlength="2" style="display:none" placeholder="?">
            </div>
            <div class="sym-item"><label>事假</label>
                <select id="sp" onchange="onSS(this,'spc')"><option value="○">○</option><option value="△" selected>△</option><option value="√">√</option><option value="×">×</option><option value="◇">◇</option><option value="☆">☆</option><option value="c">自定义</option></select>
                <input type="text" id="spc" maxlength="2" style="display:none" placeholder="?">
            </div>
            <div class="sym-item"><label>公假</label>
                <select id="su" onchange="onSS(this,'suc')"><option value="○">○</option><option value="△">△</option><option value="√" selected>√</option><option value="×">×</option><option value="◇">◇</option><option value="☆">☆</option><option value="c">自定义</option></select>
                <input type="text" id="suc" maxlength="2" style="display:none" placeholder="?">
            </div>
        </div>

        <button class="btn btn-primary" id="runBtn" onclick="runProcess()" style="margin-top:14px">
            <div class="spinner" id="runSp"></div>
            <span id="runTxt">🚀 开始整改</span>
        </button>
        <button class="btn btn-secondary" onclick="goStep1()" style="margin-top:6px">← 重新选择过程性考核文件</button>

        <div class="log-area" id="logArea"></div>
        <div class="result-box" id="resultBox">
            <p>✅ 整改完成！</p>
            <div class="path" id="resultPath"></div>
        </div>
    </div>
</div>

<script>
let scoreItems = [];
let assessmentFileSaved = null;

function onFC(inp,wid,nid){
    const w=document.getElementById(wid),n=document.getElementById(nid);
    if(inp.files.length>0){w.classList.add('has-file');n.className='fn';n.textContent='✓ '+inp.files[0].name}
}
function onSS(sel,cid){const c=document.getElementById(cid);if(sel.value==='c'){c.style.display='inline';c.focus()}else{c.style.display='none';c.value=''}}
function gSym(sid,cid){const s=document.getElementById(sid);return s.value==='c'?(document.getElementById(cid).value||'?'):s.value}
function addLog(m,e){const a=document.getElementById('logArea');a.classList.add('show');const l=document.createElement('div');l.className='log-line'+(e?' error':'');l.textContent=m;a.appendChild(l);a.scrollTop=a.scrollHeight}

function goStep1(){
    document.getElementById('step1').classList.add('active');
    document.getElementById('step2').classList.remove('active');
    document.getElementById('dot1').className='step-dot active';
    document.getElementById('dot2').className='step-dot';
}

async function parseFile(){
    const f=document.getElementById('af').files[0];
    if(!f){alert('请选择过程性考核文件');return}
    const btn=document.getElementById('parseBtn'),sp=document.getElementById('parseSp'),bt=document.getElementById('parseTxt');
    btn.disabled=true;sp.style.display='block';bt.textContent='读取中...';
    const fd=new FormData();fd.append('assessment',f);
    try{
        const r=await fetch('/parse',{method:'POST',body:fd});
        const res=await r.json();
        if(res.success){
            assessmentFileSaved=f;
            scoreItems=res.score_items;
            document.getElementById('parseInfo').textContent=
                '📋 '+res.filename+' — '+res.pages+'页 '+res.students+'人 — '+res.score_items.length+'个分项';
            // Build decimal grid
            const grid=document.getElementById('decGrid');
            grid.innerHTML='';
            res.score_items.forEach((item,i)=>{
                const d=document.createElement('div');d.className='dec-item';
                const nm=item.replace(/\\d+%/g,'').replace(/[（()）]/g,'').trim();
                d.innerHTML='<span class="name" title="'+item+'">'+nm+'</span><input type="number" id="dec_'+i+'" value="2" min="0" max="6">';
                grid.appendChild(d);
            });
            // Switch to step 2
            document.getElementById('step1').classList.remove('active');
            document.getElementById('step2').classList.add('active');
            document.getElementById('dot1').className='step-dot done';
            document.getElementById('dot2').className='step-dot active';
        }else{alert('读取失败：'+res.error)}
    }catch(e){alert('请求失败：'+e.message)}
    btn.disabled=false;sp.style.display='none';bt.textContent='📖 读取文件';
}

async function runProcess(){
    const sf=document.getElementById('sf').files[0];
    if(!sf){alert('请选择支撑材料文件');return}
    if(!assessmentFileSaved){alert('请先读取过程性考核文件');return}
    const btn=document.getElementById('runBtn'),sp=document.getElementById('runSp'),bt=document.getElementById('runTxt');
    btn.disabled=true;sp.style.display='block';bt.textContent='处理中...';
    document.getElementById('logArea').innerHTML='';document.getElementById('logArea').classList.add('show');
    document.getElementById('resultBox').classList.remove('show');

    // Build decimal_map
    const dm={};
    scoreItems.forEach((_,i)=>{
        const v=document.getElementById('dec_'+i);
        if(v) dm[i]=parseInt(v.value)||0;
    });

    const fd=new FormData();
    fd.append('assessment',assessmentFileSaved);
    fd.append('support',sf);
    fd.append('decimal_map',JSON.stringify(dm));
    fd.append('sym_sick',gSym('ss','ssc'));
    fd.append('sym_personal',gSym('sp','spc'));
    fd.append('sym_public',gSym('su','suc'));
    fd.append('date_fmt',document.getElementById('dateFmt').value);
    try{
        addLog('上传文件中...');
        const r=await fetch('/process',{method:'POST',body:fd});
        const res=await r.json();
        if(res.success){for(const l of res.logs)addLog(l);addLog('✅ 处理完成！');
            document.getElementById('resultBox').classList.add('show');
            document.getElementById('resultPath').textContent='输出文件：'+res.output_path;
        }else{addLog('❌ 错误：'+res.error,true);if(res.logs)for(const l of res.logs)addLog(l,true)}
    }catch(e){addLog('❌ 请求失败：'+e.message,true)}
    btn.disabled=false;sp.style.display='none';bt.textContent='🚀 开始整改';
}
</script>
</body>
</html>'''


class Handler(http.server.BaseHTTPRequestHandler):
    def log_message(self, *args): pass

    def do_GET(self):
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.end_headers()
        self.wfile.write(HTML_PAGE.encode('utf-8'))

    def do_POST(self):
        if self.path == '/parse':
            self._handle_parse()
        elif self.path == '/process':
            self._handle_process()
        else:
            self.send_response(404); self.end_headers()

    def _parse_multipart(self):
        content_type = self.headers.get('Content-Type', '')
        boundary = content_type.split('boundary=')[1].encode()
        content_length = int(self.headers.get('Content-Length', 0))
        body = self.rfile.read(content_length)
        parts = body.split(b'--' + boundary)
        files = {}; params = {}
        for part in parts:
            if b'Content-Disposition' not in part: continue
            header_end = part.find(b'\r\n\r\n')
            if header_end < 0: continue
            header = part[:header_end].decode('utf-8', errors='replace')
            data = part[header_end + 4:]
            if data.endswith(b'\r\n'): data = data[:-2]
            name_match = re.search(r'name="([^"]+)"', header)
            if not name_match: continue
            name = name_match.group(1)
            filename_match = re.search(r'filename="([^"]+)"', header)
            if filename_match:
                fname = filename_match.group(1)
                fpath = os.path.join(UPLOAD_DIR, fname)
                with open(fpath, 'wb') as f: f.write(data)
                files[name] = (fpath, fname)
            else:
                params[name] = data.decode('utf-8')
        return files, params

    def _handle_parse(self):
        """读取过程性考核文件，返回分项名称列表"""
        files, params = self._parse_multipart()
        assessment = files.get('assessment')
        if not assessment:
            self._json({'success': False, 'error': '缺少文件'}); return
        fpath, fname = assessment
        try:
            pages = parse_assessment(fpath)
            # 从第一页提取分项名称（不含合计）
            score_start = pages[0].get('score_start_col', 15) if pages else 15
            score_items = [v for c, v in pages[0]['header_labels'] if c >= score_start] if pages else []
            total_students = sum(len(p['students']) for p in pages)
            self._json({
                'success': True,
                'filename': fname,
                'pages': len(pages),
                'students': total_students,
                'score_items': score_items,
            })
        except Exception as e:
            import traceback
            self._json({'success': False, 'error': str(e)})
        # Don't delete — need the file for process step
        # (it stays in UPLOAD_DIR)

    def _handle_process(self):
        """处理整改"""
        files, params = self._parse_multipart()
        assessment = files.get('assessment')
        support = files.get('support')
        if not assessment or not support:
            self._json({'success': False, 'error': '缺少文件'}); return
        assessment_path = assessment[0]
        support_path = support[0]

        # Parse decimal_map
        decimal_map = None
        dm_str = params.get('decimal_map', '')
        if dm_str:
            try:
                raw = json.loads(dm_str)
                decimal_map = {int(k): int(v) for k, v in raw.items()}
            except: pass

        att_map = {
            '病假': params.get('sym_sick', '○'),
            '事假': params.get('sym_personal', '△'),
            '公假': params.get('sym_public', '√'),
        }

        script_dir = os.path.dirname(os.path.abspath(__file__))
        output_dir = os.path.join(script_dir, 'output')

        logs = []
        class LC:
            def write(self, m):
                if m.strip(): logs.append(m.strip())
            def flush(self): pass

        old = sys.stdout; sys.stdout = LC()
        try:
            # 默认小数位数取 decimal_map 中的最大值，或2
            default_dp = max(decimal_map.values()) if decimal_map else 2
            date_fmt = params.get('date_fmt', 'MM.dd')
            result = process(assessment_path, support_path, output_dir, default_dp, att_map, decimal_map, date_fmt)
            sys.stdout = old
            self._json({'success': True, 'logs': logs, 'output_path': result})
        except Exception as e:
            sys.stdout = old
            import traceback
            self._json({'success': False, 'error': str(e), 'logs': logs + [traceback.format_exc()]})

        for name, (fp, fn) in files.items():
            try: os.remove(fp)
            except: pass

    def _json(self, data):
        self.send_response(200)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.end_headers()
        self.wfile.write(json.dumps(data, ensure_ascii=False).encode('utf-8'))


def main():
    server = http.server.HTTPServer(('127.0.0.1', PORT), Handler)
    url = f'http://127.0.0.1:{PORT}'
    print(f'🚀 工具已启动：{url}')
    print(f'   在浏览器中打开以使用')
    print(f'   按 Ctrl+C 停止')
    threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    try: server.serve_forever()
    except KeyboardInterrupt: print('\n已停止'); server.shutdown()
    finally: shutil.rmtree(UPLOAD_DIR, ignore_errors=True)


if __name__ == '__main__':
    main()
