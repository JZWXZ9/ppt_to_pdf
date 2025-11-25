import office
import os
from concurrent.futures import ThreadPoolExecutor

file_path = r"D:\G\电路"
func_list = [office.ppt.ppt2pdf, office.word.docx2pdf, office.excel.excel2pdf]

def get_file_dir(path: str) -> list[str] :
    return [os.path.join(path, name) for name in os.listdir(path) if os.path.isdir(os.path.join(path, name))]

def batch_trans(path, function):
    print(f"Proccessing directory:{path}")
    for name in get_file_dir(path):
        if os.path.isdir(os.path.join(path, name)):
            batch_trans(os.path.join(path, name), function)
    function(path, path)
    print(f"\n{path} done")

def main():
    print("1, ppt to pdf", "2, word to pdf", "3, excel to pdf", sep="\n")
    func_chosen = func_list[int(input("Choose a function and input from[1, 2, 3]:"))-1]
    batch_trans(path=file_path, function=func_chosen)

if __name__ == "__main__":
    main()


