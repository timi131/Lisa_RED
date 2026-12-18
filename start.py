"""Docker launches Streamlit by default and preserves the original CLI flags."""
import os
import sys

if __name__ == '__main__':
    args = sys.argv[1:]
    if args and args[0] != 'web':
        from calculator import main
        sys.exit(main())
    os.execv(sys.executable, [sys.executable, '-m', 'streamlit', 'run', 'app.py',
                             '--server.address=0.0.0.0', '--server.port=8501', *args[1:]])
