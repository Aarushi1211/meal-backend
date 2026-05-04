from fastapi import FastAPI
from pydantic import BaseModel
from openpyxl import Workbook, load_workbook
from fastapi.middleware.cors import CORSMiddleware
import os

app = FastAPI()   # ✅ FIRST create app

# ✅ THEN add middleware
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

FILE_NAME = "data.xlsx"

class UserData(BaseModel):
    username: str
    mealType: str
    payment: str

# Create file if not exists
if not os.path.exists(FILE_NAME):
    wb = Workbook()
    ws = wb.active
    ws.append(["SrNo", "Username", "MealType", "Payment"])
    wb.save(FILE_NAME)

@app.get("/")
def read_root():
    return {"message": "API working"}

@app.post("/save")
def save_data(data: UserData):
    wb = load_workbook(FILE_NAME)
    ws = wb.active

    # Prevent duplicate users
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[1] == data.username:
            return {"message": "User already exists"}

    srno = ws.max_row
    ws.append([srno, data.username, data.mealType, data.payment])
    wb.save(FILE_NAME)

    return {"message": "Saved successfully"}


@app.get("/view")
def view_data():
    wb = load_workbook(FILE_NAME)
    ws = wb.active

    data = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        data.append(row)

    return {"data": data}
