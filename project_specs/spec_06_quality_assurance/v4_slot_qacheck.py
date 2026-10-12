# -*- coding: utf-8 -*-
import argparse, json
from pptx import Presentation
from project_specs.spec_04_layout_analysis.template_slot_miner import summarize_slots
from project_specs.spec_06_quality_assurance.quality_validator import validate_pptx

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--pptx', required=True)
    ap.add_argument('--out-json', default='')
    ap.add_argument('--max-slides', type=int, default=0)
    args = ap.parse_args()
    prs = Presentation(args.pptx)
    n = args.max_slides or len(prs.slides)
    data={'slides':[], 'issues': validate_pptx(args.pptx)}
    for i, slide in enumerate(list(prs.slides)[:n], start=1):
        data['slides'].append({'slide': i, 'slots': summarize_slots(slide)})
    if args.out_json:
        with open(args.out_json,'w',encoding='utf-8') as f: json.dump(data,f,ensure_ascii=False,indent=2)
        print(f'✅ Saved: {args.out_json}')
    else:
        print(json.dumps(data, ensure_ascii=False, indent=2))
if __name__=='__main__':
    main()
