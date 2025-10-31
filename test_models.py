import os
import sys

sys.path.append('.')

try:
    import app
except Exception as e:
    print("Failed to import app:", e)
    raise SystemExit(1)

models = [f for f in os.listdir('.') if f.startswith('data_model') and f.endswith('.xlsx')]
models.sort()

if not models:
    print('No data_model*.xlsx files found')
    raise SystemExit(0)

print('Testing models:', models)

results = []
for m in models:
    print('\n=== Testing', m, '===')
    try:
        ok, msg = app.generate_certificates(m)
        print('Result:', ok, msg)
        results.append((m, ok, msg))
    except Exception as e:
        print('Error while processing', m, ':', e)
        results.append((m, False, str(e)))

print('\nSummary:')
for m, ok, msg in results:
    print('-', m, '=>', 'OK' if ok else 'FAIL', '|', msg)


