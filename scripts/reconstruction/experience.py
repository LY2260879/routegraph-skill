"""Search the local, source-linked drawing experience index using simple keywords."""
import argparse
import json
from pathlib import Path

INDEX = Path(__file__).resolve().parents[2]/'references/experience/index.json'


def search(query, index_path=INDEX):
    index_path = Path(index_path)
    index = json.loads(index_path.read_text(encoding='utf-8-sig'))
    if index.get('schema_version') != 'routegraph.experience.v1':
        raise ValueError('Unsupported experience index')
    terms = query.lower().split()
    results = []
    ids = set()
    for entry in index['entries']:
        if entry['id'] in ids:
            raise ValueError('Duplicate experience ID')
        ids.add(entry['id'])
        path = (index_path.parent/entry['file']).resolve()
        if not path.is_relative_to(index_path.parent.resolve()) or not path.is_file():
            raise ValueError('Experience reference is missing or outside the library')
        text = ' '.join([entry['title']]+entry['tags']).lower()
        score = sum(term in text for term in terms)
        if not terms or score:
            results.append(dict(id=entry['id'],title=entry['title'],score=score,
                                reference=str(path),source=entry['source'],lessons=entry['lessons'],example=entry['example']))
    return sorted(results,key=lambda entry:(-entry['score'],entry['id']))


def main():
    import sys
    sys.stdout.reconfigure(encoding='utf-8')
    parser=argparse.ArgumentParser()
    parser.add_argument('query',nargs='?',default='')
    args=parser.parse_args()
    print(json.dumps(search(args.query),ensure_ascii=False,indent=2))


if __name__=='__main__':
    main()
