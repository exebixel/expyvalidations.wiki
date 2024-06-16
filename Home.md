# Welcome to the expyvalidations wiki!

ExPyValidations is a Python library that provides a set of functions to validate data. It is designed to be simple to use and easy to extend. It is also designed to be flexible and to allow you to define your own validation functions.

## Installation

To install ExPyValidations, you can use pip:

```bash
pip install expyvalidations
```

## Quick Start

```python
from expyvalidations import ExpyValidations
from expyvalidations import ValidateException

def validate_age(value):
    if value < 18:
        raise ValidateException('The age must be greater than or equal to 18')
    return value

exp = ExpyValidations(file_path='path_to_excel_file.xlsx')

exp.add_columns(key='name', name=['nome', 'cliente'])
exp.add_columns(key='age', name='idade', types='int', custom_function_after=validate_age)

exp.check_all()
if exp.has_errors():
    errors = exp.get_errors()
    for error in errors:
        print(error)
else:
    result = exp.get_result()
    for row in result:
        print(row)
```


## Usage

### ExPyValidations class

To use ExPyValidations, you need to import the class `ExpyValidations` from the module `expyvalidations`:

```python
from expyvalidations import ExpyValidations
```

Then, you can create an instance of the `ExpyValidations` class and use its methods to validate data:

You need to pass the path of the excel file (.xlsx, .xls) to the `ExPyValidations` class.

```python
exp = ExpyValidations(file_path='path_to_excel_file.xlsx')
```

Optionally, you can pass the sheet name to the `ExPyValidations` class and the row number of the header row (default = 1).

```python
exp = ExpyValidations(file_path='path_to_excel_file.xlsx', sheet_name='Sheet1', header_row=1)
```

### exp.add_columns()

To add columns to the validation, you can use the `add_columns` method:

Parameters:
- `key`: The key that will be returned in the validation results (required)
- `name`: The name of the column that will be searched in the header row, 
can be a string or a list of strings (required)
- `types`: The type of the column
(string, int, float, str, date, time, bool, cpf, email, sex, uuid) (default = 'string')
- `required`: Whether the column is required or not (default = True)
- `default`: The default value of the column (default = None)
- `custom_function_before`: A custom function to validate the column before the built-in validation functions are applied (default = None)
- `custom_function_after`: A custom function to validate the column after the built-in validation functions are applied (default = None)

##### Basic Example:

```python
exp.add_columns(key='name', name=['nome', 'cliente'])
```

##### Example with types and required:

```python
exp.add_columns(key='age', name='idade', types='int', required=True)
```

##### Example with default:

```python
exp.add_columns(key='city', name='cidade', default='São Paulo')
```

##### Example with custom functions:

To use custom functions, you need to define the custom functions before calling the `add_columns` method, and custom functions must receive the value of the cell as a parameter and return the handled value, or raise an ValidateException if the value is invalid.

```python
from expyvalidations import ValidateException

def validate_age(value):
    if value < 18:
        raise ValidateException('The age must be greater than or equal to 18')
    return value

exp.add_columns(key='age', name='idade', types='int', custom_function_after=validate_age)

```


### exp.check_all()

To perform the validations on all columns, you can use the `check_all` method:

Parameters:
- `check_row`: A function that recives a dictionary with the values of the row and returns the new dictionary with the values handled or raises an ValidateException if the row is invalid (default = None)
- `check_duplicated_keys`: a list of keys to check for duplicated values (default = None)

Return a boolean value indicating whether the data is valid or not.

```python
result = exp.check_all()
```

##### Example:

```python
result = exp.check_all(check_duplicated_keys=['name'])
```

##### Example with check_row:

To use the `check_row` parameter, you need to define the custom function before calling the `check_all` method, and the custom function must receive a dictionary with the values of the row and return the new dictionary with the values handled or raise an ValidateException if the row is invalid.

```python
from expyvalidations import ValidateException

def check_row(row: dict) -> dict:
    if row['state'] is None and row['city'] is not None:
        raise ValidateException('The state is required when the city is informed')
    return row

exp.check_all(check_row=check_row)
```

### exp.has_errors()

To check if there are errors in the validation, you can use the `has_errors` method:

Return a boolean value indicating whether there are errors in the validation or not.

```python
has_errors = exp.has_errors()
```

### exp.get_errors()

To get the details of the errors in the validation, you can use the `get_errors` method:

Return a list of dictionaries with the details of the errors in the validation.

```python
errors = exp.get_errors()

for error in errors:
    print(error)

```

##### Result Example:

```python
[
    {
        'type': 'Error',
        'row': 2,
        'column': 'name',
        'message': 'The name is required'
    },
    {
        'type': 'Error',
        'row': 3,
        'column': 'age',
        'message': 'The age must be greater than or equal to 18'
    }
]
```


### exp.get_result()


To get the result of the validation, you can use the `get_result` method:

Return a list of dictionaries with the values of the rows and the result of the validation.

```python
result = exp.get_result()

for row in result:
    print(row)

```

##### Result Example:

```python
[
    {
        'name': 'John Doe',
        'age': 25,
        'city': 'New York',
        'state': 'NY'
    },
    {
        'name': 'Jane Doe',
        'age': 17,
        'city': 'Los Angeles',
        'state': 'CA'
    }
]
```

## Built-in Validation Functions

ExPyValidations provides a set of built-in validation functions that can be used to validate the data:

- `string`: The value must be a string
- `int`: The value must be an integer
- `float`: The value must be a float
- `str`: The value must be a string
- `date`: The value must be a date in the format 'YYYY-MM-DD'
- `time`: The value must be a time in the format 'HH:MM:SS'
- `bool`: The value must be a boolean (True or False)
- `cpf`: The value must be a valid CPF (Brazilian ID)
- `email`: The value must be a valid email
- `sex`: The value must be 'M' or 'F'
- `uuid`: The value must be a valid UUID

## Custom Validation Functions

You can define your own validation functions to validate the data. To use custom functions, you need to define the custom functions before calling the `add_columns` method, and custom functions must receive the value of the cell as a parameter and return the handled value, or raise an ValidateException if the value is invalid.

```python
from expyvalidations import ValidateException

def validate_age(value):
    if value < 18:
        raise ValidateException('The age must be greater than or equal to 18')
    return value

exp.add_columns(key='age', name='idade', types='int', custom_function_after=validate_age)
```

### Before and After Custom Functions

The custom functions can be defined to run before or after the built-in validation functions. To define a custom function to run before the built-in validation functions, you can use the `custom_function_before` parameter. To define a custom function to run after the built-in validation functions, you can use the `custom_function_after` parameter.

 - If the custom function before raise an ValidateException, the built-in validation functions will not be applied.

- If the built-in validation functions raise an ValidateException, the custom function after will not be applied.

##### File:
```csv
name,idade
John Doe,has
Jane Doe,17
```

##### Code:
```python
from expyvalidations import ValidateException

def custom_function_before(value):
    print('Before:', value)
    return value

def custom_function_after(value):
    print('After:', value)
    return value

exp.add_columns(key='age', name='idade', types='int', custom_function_before=custom_function_before, custom_function_after=custom_function_after)

print(exp.check_all())
```

##### Result:

```
Before: has

Before: 17
After: 17

False
```

