import json
import os
import sys
sys.stdout.reconfigure(encoding='utf-8')
log_path = sys.argv[1] if len(sys.argv) > 1 else os.environ.get('TRANSCRIPT_PATH', '')
if not log_path:
    raise SystemExit('Usage: python print_transcript.py <transcript_jsonl_path> (or set TRANSCRIPT_PATH)')
for line in open(log_path, encoding='utf-8'):
    if '"type":"USER_INPUT"' in line:
        data = json.loads(line)
        content = data.get('content', '')
        if 'UI' in content or 'تقرير' in content or 'المشكلة' in content or 'ملاحظات' in content or 'المطلوب' in content:
            print('--- USER INPUT ---')
            print(content)
