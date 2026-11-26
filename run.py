"""入口。python run.py --jd jd.txt --resume 简历.docx"""

import sys

from resume_agent.cli import main

if __name__ == "__main__":
    sys.exit(main())
