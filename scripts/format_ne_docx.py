"""Refresh a copy using the local NoteExpress add-in in Word or WPS."""
import argparse
from pathlib import Path
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
from zipfile import ZipFile
from xml.etree import ElementTree as ET

from new_docx_output import new_docx_output


def refresh(source,out,engine='auto',style=None,timeout=90):
    if engine not in ('auto','word','wps'):
        raise ValueError('Unknown formatting engine')
    if not Path(source).is_file():
        raise FileNotFoundError(source)
    if os.path.lexists(out):
        raise FileExistsError(f'Output already exists: {out}')
    if engine!='auto':
        return refresh_one(source,out,engine,style,timeout)
    # Each host receives a fresh copy, including after a timeout in the add-in.
    failures={}
    for host in ('wps','word'):
        try:
            result=refresh_one(source,out,host,style,timeout)
        except (RuntimeError,TimeoutError) as error:
            failures[host]=str(error)
            continue
        if failures:
            result['previous_attempts']=failures
        return result
    raise RuntimeError(' | '.join(f'{host}: {reason}' for host,reason in failures.items()))


def refresh_one(source,out,engine,style,timeout):
    if os.name!='nt':
        raise ValueError('Word/WPS desktop automation requires Windows')
    if not 5<=timeout<=1800: raise ValueError('Timeout must be between 5 and 1800 seconds')
    shell=shutil.which('powershell.exe')
    if not shell: raise ValueError('Windows PowerShell is unavailable')
    with new_docx_output(out) as staged, tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as work:
        working=Path(work)/'formatting.docx'
        shutil.copyfile(source,working)
        receipt=Path(work)/'saved.json'
        args=[shell,'-NoLogo','-NoProfile','-NonInteractive','-STA','-ExecutionPolicy','Bypass',
              '-File',str(Path(__file__).with_name('ne_format_worker.ps1')),
              '-DocumentPath',str(working),'-Engine',engine,'-Receipt',str(receipt)]
        if style: args+=['-StyleName',style]
        log=Path(work)/'worker.log'
        with log.open('wb') as logfile:
            proc=subprocess.Popen(args,stdout=logfile,stderr=subprocess.STDOUT,creationflags=subprocess.CREATE_NO_WINDOW)
            try:
                deadline=time.monotonic()+timeout
                failure=receipt.with_suffix('.json.error')
                while not receipt.is_file() and not failure.is_file() and proc.poll() is None and time.monotonic()<deadline:
                    time.sleep(.25)
                if failure.is_file(): raise RuntimeError(failure.read_text(encoding='utf-8-sig'))
                if not receipt.is_file():
                    if proc.poll() is None:
                        raise TimeoutError('Formatting timed out. Last Office steps: '+log.read_text(encoding='utf-8-sig',errors='replace').strip())
                    raise RuntimeError(log.read_text(encoding='utf-8-sig',errors='replace').strip() or 'Office formatting failed')
                result=json.loads(receipt.read_text(encoding='utf-8-sig'))
            finally:
                if proc.poll() is None:
                    try:
                        proc.wait(timeout=5)
                    except subprocess.TimeoutExpired:
                        proc.kill()  # only our PowerShell worker
                        proc.wait()
        shutil.copyfile(working,staged)
        with ZipFile(staged) as z:
            if z.testzip(): raise ValueError('Invalid saved DOCX')
            ET.fromstring(z.read('word/document.xml'))
    return result


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('source',type=Path)
    p.add_argument('--out',type=Path,required=True)
    p.add_argument('--engine',choices=['auto','word','wps'],default='auto')
    p.add_argument('--style')
    p.add_argument('--timeout',type=int,default=90)
    args=p.parse_args()
    try:
        print(json.dumps(refresh(args.source,args.out,args.engine,args.style,args.timeout),ensure_ascii=False))
    except (OSError,ValueError,RuntimeError,ET.ParseError) as exc:
        print(str(exc),file=sys.stderr); return 1
    return 0

if __name__=='__main__':
    sys.exit(main())

