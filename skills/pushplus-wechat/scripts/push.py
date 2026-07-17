#!/usr/bin/env python3
"""
Send a message via pushplus (http://www.pushplus.plus) to WeChat.

Environment:
    PUSHPLUS_TOKEN: pushplus token. Can be overridden by --token.

Example:
    python push.py --content "hello world"
    python push.py --title "构建结果" --content "部署成功" --template markdown
"""

import argparse
import os
import sys
from urllib import request, parse, error

API_URL = "http://www.pushplus.plus/send"


def send(token: str, title: str, content: str, template: str = "html", topic: str = "") -> dict:
    data = {
        "token": token,
        "title": title,
        "content": content,
        "template": template,
    }
    if topic:
        data["topic"] = topic

    headers = {"Content-Type": "application/x-www-form-urlencoded"}
    encoded = parse.urlencode(data).encode("utf-8")
    req = request.Request(API_URL, data=encoded, headers=headers, method="POST")

    try:
        with request.urlopen(req, timeout=15) as resp:
            body = resp.read().decode("utf-8")
    except error.HTTPError as exc:
        raise RuntimeError(f"HTTP error {exc.code}: {exc.read().decode('utf-8')}") from exc
    except Exception as exc:
        raise RuntimeError(f"Request failed: {exc}") from exc

    return body


def main():
    parser = argparse.ArgumentParser(description="Send a pushplus message to WeChat")
    parser.add_argument("--token", default=os.environ.get("PUSHPLUS_TOKEN"), help="pushplus token")
    parser.add_argument("--title", default="WorkBuddy 通知", help="message title")
    parser.add_argument("--content", required=True, help="message content")
    parser.add_argument("--template", default="html", help="message template (html/txt/markdown/json)")
    parser.add_argument("--topic", default="", help="optional topic for group push")
    args = parser.parse_args()

    if not args.token:
        print("Error: pushplus token is required. Set PUSHPLUS_TOKEN env or pass --token.", file=sys.stderr)
        sys.exit(1)

    response = send(args.token, args.title, args.content, args.template, args.topic)
    print(response)


if __name__ == "__main__":
    main()
