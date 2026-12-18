#!/usr/bin/env python3
import argparse
import json
import os
import sqlite3
import sys
from datetime import datetime


def get_default_db_path() -> str:
    return os.path.expanduser("~/.local/share/kilo/kilo.db")


def get_latest_session(cur: sqlite3.Cursor) -> tuple[str, str]:
    row = cur.execute("""
        SELECT id, title
        FROM session
        ORDER BY time_updated DESC
        LIMIT 1
    """).fetchone()
    if not row:
        sys.exit("Erreur : Aucune session trouvée dans la base de données.")
    return row[0], row[1] or "Sans titre"


def list_sessions(cur: sqlite3.Cursor, limit: int = 10) -> None:
    rows = cur.execute("""
        SELECT id, title, time_updated
        FROM session
        ORDER BY time_updated DESC
        LIMIT ?
    """, (limit,)).fetchall()
    if not rows:
        print("Aucune session trouvée.")
        return
    print(f"{'ID':<38} | {'Mise à jour':<19} | Titre")
    print("-" * 80)
    for sid, title, ts in rows:
        dt = datetime.fromtimestamp(ts / 1000).strftime("%Y-%m-%d %H:%M:%S") if ts else "N/A"
        print(f"{sid:<38} | {dt:<19} | {title or 'Sans titre'}")


def export_session(cur: sqlite3.Cursor, session_id: str) -> str:
    session_info = cur.execute(
        "SELECT title, time_created FROM session WHERE id = ?", (session_id,)
    ).fetchone()
    if not session_info:
        sys.exit(f"Erreur : Session '{session_id}' introuvable.")

    title, time_created = session_info
    dt_str = (
        datetime.fromtimestamp(time_created / 1000).strftime("%Y-%m-%d %H:%M:%S")
        if time_created
        else "Inconnue"
    )

    rows = cur.execute("""
        SELECT m.id, m.data, p.data
        FROM message m
        JOIN part p ON p.message_id = m.id
        WHERE m.session_id = ?
        ORDER BY m.time_created ASC, p.rowid ASC
    """, (session_id,)).fetchall()

    out = [
        f"# Session Kilo Code : {title or 'Sans titre'}",
        f"- **ID** : `{session_id}`",
        f"- **Date** : {dt_str}\n",
    ]
    last_msg_id = None

    for msg_id, msg_raw, part_raw in rows:
        msg = json.loads(msg_raw)
        part = json.loads(part_raw)
        ptype = part.get("type")

        if ptype not in ("text", "tool", "reasoning"):
            continue

        if msg_id != last_msg_id:
            role = msg.get("role", "unknown").upper()
            out.append(f"\n---\n\n## {role}\n")
            last_msg_id = msg_id

        if ptype == "reasoning":
            thought = part.get("text", "").strip()
            if thought:
                out.append(
                    f"<details><summary>💭 Réflexion de l'assistant</summary>\n\n{thought}\n\n</details>\n"
                )

        elif ptype == "text":
            text = part.get("text", "").strip()
            if text:
                out.append(text)

        elif ptype == "tool":
            tool_name = part.get("tool") or part.get("name", "unknown_tool")
            state = part.get("state", {})
            inp = state.get("input") or part.get("input", {})

            if tool_name in ("bash", "execute_command", "run_command") or "command" in inp:
                cmd = inp.get("command", "")
                output = state.get("output", "")
                out.append(f"\n> **Commande exécutée (`{tool_name}`)** :\n> ```bash\n> {cmd}\n> ```")
                if output:
                    preview = output if len(output) <= 1500 else output[:1500] + "\n... [sortie tronquée]"
                    out.append(f"<details><summary>Sortie</summary>\n\n```\n{preview}\n```\n</details>\n")

            elif tool_name in ("write", "edit", "apply_diff", "write_to_file", "replace_in_file") or "filePath" in inp or "path" in inp:
                fpath = inp.get("filePath") or inp.get("path") or inp.get("target_file", "fichier inconnu")
                out.append(f"- **Fichier (`{tool_name}`)** : `{fpath}`")

            else:
                summary = json.dumps(inp, ensure_ascii=False)[:200]
                out.append(f"- **Outil (`{tool_name}`)** : `{summary}`")

    return "\n".join(out).strip() + "\n"


def main():
    parser = argparse.ArgumentParser(description="Exporte une session Kilo Code SQLite en Markdown.")
    parser.add_argument("session_id", nargs="?", help="ID de la session (par défaut : la plus récente)")
    parser.add_argument("-o", "--output", help="Fichier de sortie (par défaut : <session_id>.md)")
    parser.add_argument("-l", "--list", action="store_true", help="Lister les 10 dernières sessions")
    parser.add_argument("--db", default=get_default_db_path(), help="Chemin vers kilo.db")
    parser.add_argument("--stdout", action="store_true", help="Afficher directement dans le terminal (utile pour copier)")

    args = parser.parse_args()

    if not os.path.exists(args.db):
        sys.exit(f"Erreur : Base SQLite introuvable à l'emplacement '{args.db}'.")

    conn = sqlite3.connect(f"file:{args.db}?mode=ro", uri=True)
    cur = conn.cursor()

    if args.list:
        list_sessions(cur)
        return

    if args.session_id:
        session_id = args.session_id
    else:
        session_id, title = get_latest_session(cur)
        print(f"Aucune ID fournie → sélection automatique de la dernière session : '{title}' ({session_id})", file=sys.stderr)

    markdown = export_session(cur, session_id)

    if args.stdout:
        print(markdown)
    else:
        output_file = args.output or f"kilo_{session_id[:8]}.md"
        with open(output_file, "w", encoding="utf-8") as f:
            f.write(markdown)
        print(f"Session exportée avec succès dans : {output_file}")


if __name__ == "__main__":
    main()
