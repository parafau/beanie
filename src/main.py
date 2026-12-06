import subprocess as sp

def fileadd():
    print("current location: ",sp("pwd"))
    fileloc = input("enter file location: ")
    sp(["cp", fileloc, "./storage/"])

while True:
    command = input("enter command")
    if command == "exit": break;
    elif command == "add": fileadd();