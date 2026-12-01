#!/usr/bin/env python3
"""Fill the retained Word master; export using native Microsoft Word."""
from __future__ import annotations
import argparse
from copy import deepcopy
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
from xml.dom import minidom

from checks import validate, money, money_text, PENDING, PROJECT_FIELDS, LEADER_FIELDS
from wordml import children, first, text, paragraph, element, read_docx, write_docx, signature_hash

VERSION = '1.0.0'
HERE = Path(__file__).resolve().parent
ASSETS = HERE.parent / 'assets'
KEYS = ('purpose','content','related_work','innovation','route','schedule','foundation')
SECTION_FILES = {k:f'{i:02d}-{k}.json' for i,k in enumerate(KEYS,1)}
BUSINESS = ('计算、分析、测试费','能源动力费','会议、差旅费','文献检索费','论文出版费')


def load_json(path):
    return json.loads(path.read_text(encoding='utf-8-sig'))


def units(value):
    return len(re.findall(r'[\u3400-\u9fff\uf900-\ufaff]|[A-Za-z]+(?:[-\x27][A-Za-z]+)*|\d+(?:\.\d+)?', value))


def validate_blocks(blocks, root, label, final=False):
    errors, warnings = [], []
    if not isinstance(blocks,list):
        return [f'{label} 须为段落块数组'],[]
    for i, block in enumerate(blocks):
        where=f'{label}[{i}]'
        if not isinstance(block,dict) or block.get('type') not in ('paragraph','heading','image','table','equation'):
            errors.append(where+' 的 type 须为 paragraph/heading/image/table/equation');continue
        kind=block['type']
        if kind in ('paragraph','heading','equation'):
            if not isinstance(block.get('text'),str):errors.append(where+'.text 须为字符串')
            elif not block['text'].strip() or PENDING.search(block['text']):
                (errors if final else warnings).append(where+' 正文为空或待补充')
        elif kind=='image':
            if not isinstance(block.get('path'),str) or not block['path']:
                errors.append(where+'.path 须为图片相对路径');continue
            file=(root/block['path']).resolve()
            if not file.is_relative_to(root.resolve()):errors.append(where+' 图片须位于项目目录内')
            elif not file.is_file():errors.append(where+' 图片不存在：'+block['path'])
            elif file.suffix.lower() not in ('.png','.jpg','.jpeg'):errors.append(where+' 图片只接受 PNG/JPEG')
            width=block.get('width_cm',14)
            if isinstance(width,bool) or not isinstance(width,(int,float)) or not 1<=width<=15.5:
                errors.append(where+'.width_cm 须为 1–15.5')
            if not isinstance(block.get('caption'),str) or not block['caption'].strip():errors.append(where+' 缺少图题')
            elif PENDING.search(block['caption']):(errors if final else warnings).append(where+' 图题待补充')
        else:
            headers,rows=block.get('headers'),block.get('rows')
            if not isinstance(headers,list) or not 1<=len(headers)<=6 or not all(isinstance(x,str) for x in headers):
                errors.append(where+' 表头须为 1–6 个字符串');continue
            if not isinstance(rows,list) or not rows or any(not isinstance(row,list) or len(row)!=len(headers) or not all(isinstance(x,str) for x in row) for row in rows):
                errors.append(where+' 表格行须与表头等宽且全为字符串')
            if not isinstance(block.get('caption'),str) or not block['caption'].strip():errors.append(where+' 缺少表题')
            elif PENDING.search(block['caption']):(errors if final else warnings).append(where+' 表题待补充')
    return errors,warnings


def check_project(root, final=False):
    data=load_json(root/'project.json')
    errors,warnings=validate(data,final)
    if errors:return data,{},[],errors,warnings,False
    for key,required in (('project',PROJECT_FIELDS),('leader',LEADER_FIELDS)):
        absent=set(required)-set(data[key])
        if absent:errors.append(key+' 缺少数据字段：'+', '.join(sorted(absent)))
    background=data.get('background')
    if not isinstance(background,dict):errors.append('缺少 background：三项原表科研与支持栏目')
    else:
        for key in ('leader_experience','advisor_projects','advisor_support'):
            value=background.get(key)
            if not isinstance(value,str):errors.append('background.'+key+' 须为字符串')
            elif not value.strip() or PENDING.search(value):(errors if final else warnings).append('background.'+key+' 待补充')
    # The original budget has five fixed business lines and three other subjects.
    used=set()
    for item in data['budget']['items']:
        name=item['category']+'.'+(item.get('name','') if item['category']=='business' else '')
        if item['category']=='business' and item.get('name','') not in BUSINESS:errors.append('原预算表无此科目：'+item.get('name',''))
        if name in used:errors.append('原预算科目重复，请先合并明细：'+item['name'])
        used.add(name)
    sections={}
    for key,file in SECTION_FILES.items():
        sections[key]=load_json(root/'sections'/file)
        e,w=validate_blocks(sections[key],root,file,final);errors+=e;warnings+=w
    refs=load_json(root/'references.json')
    if not isinstance(refs,list) or not all(isinstance(x,str) and x.strip() for x in refs):errors.append('references.json 须为真实参考文献字符串数组')
    if errors:return data,sections,refs,errors,warnings,False
    rules=load_json(root/'writing-rules.json')
    expected={'summary',*KEYS,'background.leader_experience','background.advisor_projects','background.advisor_support'}
    if not isinstance(rules,dict) or rules.get('profile') not in ('lab-standard','layout-demo') or not isinstance(rules.get('ranges'),dict) or set(rules['ranges'])!=expected:
        raise ValueError('writing-rules.json 须含 lab-standard/layout-demo 及全部 11 项范围')
    demo=rules['profile']=='layout-demo'
    if demo and ('虚构示例' not in data['project']['title'] or '虚构' not in data['project']['summary']):errors.append('示例模式只适用于明确标注虚构示例的排版样例')
    values={'summary':data['project']['summary']}
    values.update({key:' '.join(b['text'] for b in blocks if b['type']=='paragraph') for key,blocks in sections.items()})
    values.update({'background.'+key:value for key,value in data['background'].items()})
    for key in sorted(expected):
        bounds=rules['ranges'][key]
        if not isinstance(bounds,dict) or any(type(bounds.get(k)) is not int for k in ('min','max')) or not 0<=bounds['min']<=bounds['max']:
            raise ValueError('非法篇幅范围：'+key)
        n=units(values[key]);lo,hi=bounds['min'],bounds['max']
        print(f'[篇幅] {key}: 约 {n} 字，范围 {lo}–{hi}')
        if not lo<=n<=hi:(errors if final and not demo else warnings).append(f'{key} 篇幅不在 {lo}–{hi} 字范围')
    if demo:warnings.append('排版示例不作为实际项目篇幅验收')
    for name in ('master.docx','manifest.json','patterns.xml'):
        if not (root/'template'/name).is_file():errors.append('缺少原版母版资源：'+name)
    return data,sections,refs,errors,warnings,demo


def date_dot(value):
    if re.fullmatch(r'\d{4}-\d{2}(?:-\d{2})?',value):
        return '.'.join(str(int(x)) for x in value.split('-'))
    return value


def prepare(root,data,sections,refs):
    manifest=load_json(root/'template/manifest.json')
    master=root/'template/master.docx'
    if hashlib.sha256(master.read_bytes()).hexdigest()!=manifest['master_sha256']:
        raise ValueError('母版已发生改动；请恢复验证过的母版，不覆盖原版格式')
    parts,doc=read_docx(master)
    if signature_hash(doc)!=manifest['layout_signature']:raise ValueError('母版几何属性不匹配')
    body=first(doc.documentElement,'w:body');tables=children(body,'w:tbl')
    basic_rows=children(tables[1],'w:tr')
    for i in range(6,len(data['members'])):
        row=basic_rows[-1].cloneNode(True)
        for p in list(row.getElementsByTagName('w:p')):
            value=text(p).replace('member.5.',f'member.{i}.')
            p.parentNode.replaceChild(paragraph(p,value),p)
        tables[1].appendChild(row)
    p=data['project'];leader=data['leader'];budget=data['budget']
    fields={'blank':'','advisor_names':'、'.join(a['name'] for a in data['advisors']),
            'apply_date':date_dot(p['apply_date']), 'period':date_dot(p['start_month'])+'-'+date_dot(p['end_month']),
            'discipline':'学科一级门：'+p['discipline_primary']+'  学科二级类：'+p['discipline_secondary'],
            'amount_yuan':money_text(budget['total'])+'元','birth_month':date_dot(leader['birth_month']),
            'leader_contact':'宅：  手机：'+leader['phone'],
            'advisor_contacts':'；'.join('宅：  手机：'+a['phone'] for a in data['advisors']),
            'summary':p['summary']}
    for prefix,obj in (('project',p),('leader',leader),('background',data['background'])):
        fields.update({prefix+'.'+key:value for key,value in obj.items()})
    for i in range(max(6,len(data['members']))):
        member=data['members'][i] if i<len(data['members']) else {}
        fields.update({f'member.{i}.{k}':member.get(k,'') for k in ('name','student_id','major_class','college','role')})
    fields.update({'budget.'+k:money_text(budget[k]) for k in ('total','first_stage','second_stage')})
    for category,names in (('business',BUSINESS),('equipment',('',)),('trial',('',)),('materials',('',))):
        for i,name in enumerate(names):
            item=next((v for v in budget['items'] if v['category']==category and (category!='business' or v['name']==name)),{})
            prefix='item.'+category+(f'.{i}' if category=='business' else '')
            for k in ('amount','first_stage','second_stage'):
                fields[prefix+'.'+k]=money_text(item.get(k,0),True)
            fields[prefix+'.purpose']=item.get('purpose','')
    patterns=minidom.parseString((root/'template/patterns.xml').read_bytes())
    image_pattern,caption_pattern=children(first(patterns.documentElement,'w:body'),'w:p')
    images,equations=[],[]
    counts={'image':0,'table':0}

    def blocks_to_nodes(blocks,prototype,heading):
        nodes=[]
        for block in blocks:
            kind=block['type']
            if kind in ('paragraph','heading'):
                nodes.append(paragraph(prototype if kind=='paragraph' else heading,block['text'],kind=='heading'))
            elif kind=='image':
                counts['image']+=1;caption=f"图 {counts['image']}  {block['caption']}"
                token=f'[[IMAGE:{len(images)}]]'
                images.append({'token':token,'path':str((root/block['path']).resolve()),'width_cm':block.get('width_cm',14),'caption':caption})
                nodes.extend((doc.importNode(paragraph(image_pattern,token),True),doc.importNode(paragraph(caption_pattern,caption),True)))
            elif kind=='equation':
                token=f'[[MATH:{len(equations)}]]';equations.append({'token':token,'text':block['text']})
                nodes.append(doc.importNode(paragraph(image_pattern,token),True))
            else:
                counts['table']+=1;nodes.append(doc.importNode(paragraph(caption_pattern,f"表 {counts['table']}  {block['caption']}"),True))
                table=element(doc,'w:tbl');pr=first(tables[3],'w:tblPr').cloneNode(True)
                width=first(pr,'w:tblW');width.setAttribute('w:type','dxa');width.setAttribute('w:w','8880')
                table.appendChild(pr);grid=element(doc,'w:tblGrid');cw=8880//len(block['headers'])
                for _ in block['headers']:grid.appendChild(element(doc,'w:gridCol',{'w:w':cw}))
                table.appendChild(grid)
                cell_proto=children(children(tables[3],'w:tr')[4],'w:tc')[2]
                for ri,row in enumerate([block['headers']]+block['rows']):
                    tr=element(doc,'w:tr')
                    for value in row:
                        tc=element(doc,'w:tc');tcp=first(cell_proto,'w:tcPr').cloneNode(True)
                        tcw=first(tcp,'w:tcW');tcw.setAttribute('w:w',str(cw));tcw.setAttribute('w:type','dxa')
                        tc.appendChild(tcp);tc.appendChild(paragraph(children(cell_proto,'w:p')[0],value,ri==0));tr.appendChild(tc)
                    table.appendChild(tr)
                nodes.append(table)
                nodes.append(paragraph(prototype,''))
        return nodes or [paragraph(prototype,'')]

    for slot in list(doc.getElementsByTagName('w:p')):
        match=re.fullmatch(r'\{\{([^{}]+)\}\}',text(slot))
        if not match:continue
        key=match.group(1);parent=slot.parentNode
        if key.startswith('section.'):
            name=key.split('.',1)[1]
            heading=slot.previousSibling
            while heading is not None and (heading.nodeType!=heading.ELEMENT_NODE or heading.tagName!='w:p'):heading=heading.previousSibling
            nodes=blocks_to_nodes(sections[name],slot,heading or slot)
            if name=='foundation' and refs:
                nodes.append(paragraph(heading or slot,'参考文献',True))
                nodes.extend(paragraph(slot,f'[{i}] {ref}') for i,ref in enumerate(refs,1))
        else:
            if key not in fields:raise ValueError('未知模板字段：'+key)
            nodes=[paragraph(slot,line) for line in str(fields[key]).split('\n\n')]
        for node in nodes:parent.insertBefore(node,slot)
        parent.removeChild(slot)
    if re.search(r'\{\{[^{}]+\}\}',text(body)):raise ValueError('文档中仍有未填模板字段')
    # Filling text must not alter original frame/cell properties. Added members are
    # checked against the original six-row prefix and identical continuation row.
    if len(data['members'])<=6 and signature_hash(doc)!=manifest['layout_signature']:
        raise ValueError('填充过程改变了原版表格或分节参数')
    build=root/'build';build.mkdir(exist_ok=True)
    prepared=build/'prepared.docx';write_docx(prepared,parts,doc)
    job={'input_docx':str(prepared),'output_docx':str(build/'申报书.docx'),'output_pdf':str(build/'申报书.pdf'),
         'report':str(build/'word-report.json'),'images':images,'equations':equations}
    (build/'export-job.json').write_text(json.dumps(job,ensure_ascii=False,indent=2),encoding='utf-8')
    return job


def export(root,job):
    if os.name!='nt':raise ValueError('精确保留版使用 Windows 桌面 Microsoft Word 导出；本系统可填写/检查数据，但不能替换导出引擎')
    shell=shutil.which('powershell.exe')
    if not shell:raise ValueError('未找到 Windows PowerShell')
    for key in ('output_docx','output_pdf','report'):Path(job[key]).unlink(missing_ok=True)
    command=[shell,'-NoProfile','-NonInteractive','-ExecutionPolicy','Bypass','-File',str(HERE/'export_word.ps1'),'-JobPath',str(root/'build/export-job.json')]
    try:
        result=subprocess.run(command,capture_output=True,timeout=180)
    except subprocess.TimeoutExpired as exc:
        raise ValueError('Word 导出超时；检查 Word 是否有首次启动或许可提示，再重试。') from exc
    output=(result.stdout+result.stderr).decode('utf-8',errors='replace')
    (root/'build/export.log').write_text(output,encoding='utf-8')
    if result.returncode or not Path(job['output_pdf']).is_file():
        Path(job['output_pdf']).unlink(missing_ok=True)
        raise ValueError('原生 Word 导出失败；请检查已安装 Microsoft Word 与所需字体。\n'+output[-3500:])
    print('Word 源文件：'+job['output_docx']);print('PDF：'+job['output_pdf'])


def init(root):
    if root.exists() and (not root.is_dir() or any(root.iterdir())):raise ValueError('目标目录非空，拒绝覆盖')
    if not (ASSETS/'master/master.docx').is_file():raise ValueError('新建项目请使用完整 skill 中的 scripts/project.py')
    shutil.copytree(ASSETS/'project',root,dirs_exist_ok=True)
    shutil.copytree(ASSETS/'master',root/'template')
    for name in ('project.py','wordml.py','checks.py','export_word.ps1'):shutil.copy2(HERE/name,root/name)
    print('已创建原 Word 样式项目：'+str(root))


def main(argv=None):
    parser=argparse.ArgumentParser(description='大创原版 Word 模板自动填充与原生 PDF 导出')
    parser.add_argument('--version',action='version',version=VERSION)
    sub=parser.add_subparsers(dest='command',required=True)
    for command in ('init','check','build'):
        p=sub.add_parser(command);p.add_argument('directory')
        if command=='check':p.add_argument('--final',action='store_true')
    args=parser.parse_args(argv);root=Path(args.directory).expanduser().resolve()
    try:
        if args.command=='init':init(root);return 0
        final=getattr(args,'final',False)
        data,sections,refs,errors,warnings,demo=check_project(root,final)
        for message in warnings:print('[待检查] '+message)
        for message in errors:print('[错误] '+message,file=sys.stderr)
        if errors:return 1
        if args.command=='build' or final:
            job=prepare(root,data,sections,refs);export(root,job)
        print('示例检查通过（只验收排版，不代表篇幅合格）。' if demo else ('正式自动检查通过；仍须逐页审阅 PDF。' if final else '草稿检查通过。'))
        return 0
    except (OSError,ValueError,json.JSONDecodeError) as exc:
        print('[错误] '+str(exc),file=sys.stderr);return 1


if __name__=='__main__':
    sys.stdout.reconfigure(encoding='utf-8');sys.stderr.reconfigure(encoding='utf-8')
    sys.exit(main())
