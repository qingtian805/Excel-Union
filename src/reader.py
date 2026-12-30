import pyexcel

class BasicStep:
    def column_to_dict(sheet:pyexcel.Sheet, column_number: int):
        column_dict = {}
        column = sheet.column_at(column_number)
        for index in range(len(column)):
            cell = column[index]
            if not isinstance(cell, str):
                cell = str(cell)
            column_dict[cell] = index
        
        return column_dict
    
    # def 

if __name__ == "__main__":
    book = pyexcel.get_book(file_name="一年级学生考试信息1.xls")
    print(book.sheet_names())

    sheet = book.sheet_by_name("Sheet1")

    dic = BasicStep.column_to_dict(sheet, 1)
    print(dic)