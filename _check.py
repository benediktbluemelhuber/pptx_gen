import sys
try:
    import slidegen.engine as e
    import slidegen.library as lib
    import slidegen.generator as gen
    print('OK: imports')
except Exception as exc:
    print('FAIL:', exc)
    sys.exit(1)

