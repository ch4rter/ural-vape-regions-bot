"""One-time, root-only installation on the existing production host.

Reuses only the explicitly retired Openfront virtual host; backs up state first.
Does not modify .env, restart Docker, or stop the former game container.
"""
import json
import os
import shutil
import sqlite3
import subprocess
import time
from datetime import datetime
from pathlib import Path
from urllib.request import urlopen

BASE = Path('/opt/ural-vape-regions-bot/app')
CADDY = Path('/opt/shared-caddy/Caddyfile')
PROXY = 'shared-caddy-web-1'
DROPIN = Path('/etc/systemd/system/ural-vape-regions-bot.service.d/salary-web.conf')


def run(*args):
    subprocess.run(args, check=True)


def replace_host(text, block):
    marker = 'play.mrkt-ludos.ru {'
    if text.count(marker) != 1:
        raise RuntimeError('Expected exactly one Openfront host block.')
    start = text.index(marker)
    depth = 0
    for i in range(start, len(text)):
        if text[i] == '{': depth += 1
        if text[i] == '}':
            depth -= 1
            if depth == 0:
                return text[:start] + block.strip() + text[i+1:]
    raise RuntimeError('Unbalanced Caddy host block.')


def main():
    if os.geteuid() != 0 or Path(__file__).resolve().parents[1] != BASE:
        raise RuntimeError('Run as root from the production application checkout.')
    networks = json.loads(subprocess.check_output(
        ['docker','inspect',PROXY,'--format','{{json .NetworkSettings.Networks}}'],text=True))
    if not any(n.get('Gateway') == '172.21.0.1' for n in networks.values()):
        raise RuntimeError('Proxy gateway changed; inspect network before installing.')
    stamp = datetime.now().strftime('%Y%m%d-%H%M%S')
    backup = BASE.parent/'backups'/f'salary-tma-{stamp}'
    backup.mkdir(mode=0o700,parents=True)
    original = CADDY.read_bytes()
    (backup/'Caddyfile').write_bytes(original)
    old_dropin = DROPIN.read_bytes() if DROPIN.exists() else None
    if old_dropin is not None: (backup/'salary-web.conf').write_bytes(old_dropin)
    for source in (BASE/'data').glob('*.sqlite3'):
        with sqlite3.connect(f'file:{source}?mode=ro',uri=True) as src:
            with sqlite3.connect(backup/source.name) as dst:
                src.backup(dst)
                if dst.execute('PRAGMA integrity_check').fetchone()[0] != 'ok':
                    raise RuntimeError('Backup integrity check failed: '+source.name)
    candidate = backup/'Caddyfile.candidate'
    candidate.write_text(replace_host(original.decode(),(BASE/'deploy/salary-caddy-block.txt').read_text()),encoding='utf-8')
    run('docker','cp',str(candidate),PROXY+':/tmp/ural-salary-candidate')
    run('docker','exec',PROXY,'caddy','validate','--config','/tmp/ural-salary-candidate','--adapter','caddyfile')
    try:
        DROPIN.parent.mkdir(exist_ok=True)
        shutil.copyfile(BASE/'deploy/salary-web.conf',DROPIN)
        run('systemctl','daemon-reload')
        run('systemctl','restart','ural-vape-regions-bot')
        ready = False
        for _ in range(45):
            try:
                with urlopen('http://172.21.0.1:8765/health',timeout=2) as response:
                    if json.load(response).get('ok'):
                        ready = True
                        break
            except Exception:
                time.sleep(2)
        if not ready: raise RuntimeError('Mini App did not become healthy; keeping the original public route.')
        # Preserve the inode: Caddy has this file bind-mounted, not its parent.
        CADDY.write_bytes(candidate.read_bytes())
        run('docker','exec',PROXY,'caddy','reload','--config','/etc/caddy/Caddyfile','--adapter','caddyfile')
    except Exception:
        CADDY.write_bytes(original)
        run('docker','exec',PROXY,'caddy','reload','--config','/etc/caddy/Caddyfile','--adapter','caddyfile')
        if old_dropin is None: DROPIN.unlink(missing_ok=True)
        else: DROPIN.write_bytes(old_dropin)
        run('systemctl','daemon-reload')
        run('systemctl','restart','ural-vape-regions-bot')
        raise
    print('Salary Mini App route installed. Backup:',backup)


if __name__ == '__main__': main()
