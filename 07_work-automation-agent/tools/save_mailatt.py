# 메일 첨부를 글로 바꿔 앱 저장소(collection "mailatt")에 넣을 JSON 파일을 만듭니다.
# 사용: python -P save_mailatt.py <출력폴더> <messageId>|<파일이름>|<내려받은 파일 경로> ...
# 출력: <출력폴더>/<messageId>.json  →  ArtifactData set (collection "mailatt", doc_id messageId, file_path) 로 저장
import sys, os, json, subprocess, datetime

here = os.path.dirname(os.path.abspath(__file__))
out_dir = sys.argv[1]
os.makedirs(out_dir, exist_ok=True)
docs = {}
for arg in sys.argv[2:]:
    mid, name, path = arg.split("|", 2)
    r = subprocess.run([sys.executable, "-P", os.path.join(here, "read_office.py"), path], capture_output=True, text=True, encoding="utf-8", env=dict(os.environ, PYTHONIOENCODING="utf-8"))
    text = r.stdout.split("\n", 1)[1] if "\n" in r.stdout else r.stdout
    docs.setdefault(mid, []).append({"filename": name, "text": text.strip()[:8000]})
now = datetime.datetime.now(datetime.timezone.utc).isoformat()
for mid, files in docs.items():
    p = os.path.join(out_dir, mid + ".json")
    json.dump({"messageId": mid, "files": files, "at": now, "by": "Claude"}, open(p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(p)
