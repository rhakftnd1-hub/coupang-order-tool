"""규칙 버전 (대표 결정 12/22): 발주서를 만드는 규칙 파일 내용으로 짧은 번호를 만듦.
같은 번호 = 같은 규칙으로 만든 발주서. 점검 시트와 작업 기록에 남음.
사용: python3 tool/version.py            -> 지금 규칙 버전
      python3 tool/version.py 번호        -> 그 번호가 저장소의 어느 커밋(언제 고친 규칙)인지 찾기"""
import os, sys, hashlib, subprocess

# 발주서 결과에 영향을 주는 파일만 (검사기·미리보기는 빠짐)
RULE_FILES = ['build.py', 'order.py', 'parse.py', 'weights.py', 'barcode_xls.py', 'items.py', 'items.json', 'stock.py']


def rule_version(read=None):
    """read(이름) -> 바이트. 없으면 이 폴더에서 읽음. 줄바꿈 차이는 무시"""
    d = os.path.dirname(os.path.abspath(__file__))
    h = hashlib.sha1()
    for n in RULE_FILES:
        try: b = read(n) if read else open(os.path.join(d, n), 'rb').read()
        except (OSError, KeyError): b = b''
        h.update(n.encode() + b'\0' + b.replace(b'\r\n', b'\n') + b'\0')
    return h.hexdigest()[:7]


def find(ver):
    d = os.path.dirname(os.path.abspath(__file__))
    git = lambda *a: subprocess.run(['git', '-C', d, *a], capture_output=True).stdout
    for line in git('log', '--format=%H %cs %s', '--', '.').decode().splitlines():
        sha = line.split()[0]
        def read(n, sha=sha):
            r = subprocess.run(['git', '-C', d, 'show', f'{sha}:./{n}'], capture_output=True)
            if r.returncode: raise KeyError(n)
            return r.stdout
        if rule_version(read) == ver: return line
    return None


if __name__ == '__main__':
    if len(sys.argv) > 1:
        r = find(sys.argv[1])
        print(r or '이 번호의 규칙을 저장소 기록에서 못 찾았습니다 (아직 합치지 않은 수정본이었을 수 있음)')
    else:
        print(rule_version())
