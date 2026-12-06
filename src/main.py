import subprocess as sp
from pathlib import Path

def hr():
    print("--------------------------------")

def convert():
    print("files in storage: ")
    sp.run(["ls", "./storage/"])
    hr()
    fileloc = input("enter file name to convert: ")
    fileloc = "./storage/" + fileloc
    fileloc = Path(fileloc)
    try:
        sp.run(["python","scripts/notes-to-text-c.py", fileloc])
        print("converted file ", fileloc.name, " to ", fileloc.stem + ".txt")
    except Exception as e:
        print("error occurred while converting file: ", e)

def fileadd():
    print("current location: ",sp.run(["pwd"], capture_output=True, text=True).stdout)
    print("enter file location (if relative then w.r.t current location): ")
    fileloc = input("input: ")
    fileloc = Path(fileloc)
    sp.run(["cp", fileloc, "./storage/"])
    print("file ", fileloc.name, " added to storage")

while True:
    hr();
    command = input("enter command: ")
    hr();
    if command == "exit": break;
    elif command == "add": fileadd();
    elif command == "convert": convert();