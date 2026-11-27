import sqlite3
from io import BytesIO
from pathlib import Path

from fastapi import FastAPI
from fastapi.responses import FileResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from openpyxl import Workbook

app = FastAPI()

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "students.db"


# 1. 데이터베이스 초기화
def init_db():
    conn = sqlite3.connect(DB_PATH)

    conn.execute("""
        CREATE TABLE IF NOT EXISTS students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            class_name TEXT NOT NULL,
            student_no INTEGER NOT NULL,
            name TEXT NOT NULL
        )
    """)

    # 처음 실행할 때만 샘플 데이터 삽입
    count = conn.execute(
        "SELECT COUNT(*) FROM students"
    ).fetchone()[0]

    if count == 0:
        conn.executemany("""
            INSERT INTO students (class_name, student_no, name)
            VALUES (?, ?, ?)
        """, [
            ("1반", 1, "김민수"),
            ("1반", 2, "이서연"),
            ("2반", 1, "박지훈"),
        ])

    conn.commit()
    conn.close()


init_db()


# 프론트엔드에서 보낼 데이터 형식
class Student(BaseModel):
    class_name: str
    student_no: int
    name: str


# 2. 웹 페이지 제공
@app.get("/")
def home():
    return FileResponse(BASE_DIR / "index.html")


# 3. 전체 학생 조회
@app.get("/api/students")
def get_students():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row

    rows = conn.execute("""
        SELECT class_name, student_no, name
        FROM students
        ORDER BY class_name, student_no
    """).fetchall()

    result = [dict(row) for row in rows]
    conn.close()

    return result


# 4. 새로운 학생 등록
@app.post("/api/students")
def add_student(student: Student):
    conn = sqlite3.connect(DB_PATH)

    conn.execute("""
        INSERT INTO students (class_name, student_no, name)
        VALUES (?, ?, ?)
    """, (
        student.class_name,
        student.student_no,
        student.name
    ))

    conn.commit()
    conn.close()

    return {"message": "학생 등록 완료"}


# 5. 엑셀 다운로드
@app.get("/api/students/export")
def export_students():
    conn = sqlite3.connect(DB_PATH)

    rows = conn.execute("""
        SELECT class_name, student_no, name
        FROM students
        ORDER BY class_name, student_no
    """).fetchall()

    conn.close()

    # 엑셀 파일 생성
    wb = Workbook()
    ws = wb.active
    ws.title = "학생 목록"

    ws.append(["반", "번호", "이름"])

    for row in rows:
        ws.append(list(row))

    # 파일을 메모리에 저장
    output = BytesIO()
    wb.save(output)
    output.seek(0)

    # 브라우저로 엑셀 파일 전달
    return StreamingResponse(
        output,
        media_type=(
            "application/vnd.openxmlformats-officedocument"
            ".spreadsheetml.sheet"
        ),
        headers={
            "Content-Disposition":
                'attachment; filename="students.xlsx"'
        }
    )


# index.html을 같은 폴더에 둔다.
# API 경로보다 뒤에 등록한다.
