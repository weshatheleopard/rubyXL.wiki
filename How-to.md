## Create an absolute reference for a given row and column

Extend the Reference class.

Example usage 
    
    RubyXL::Reference.ind2absref(2,2) 

returns 

     "$C$3"

*snippet*

```
class RubyXL::Reference
  def self.ind2absref(row, column)
    ("$$".chars).zip(ind2ref(row, column).chars).join
  end
end
```

## Define a name for a cell on a worksheet

The below snippet extends the Worksheet class. It assumes the ind2absref extension on Reference is present and defines a name for a given cell reference. 

For example 

    worksheet.define_name(2,2, 'myname') 

will define name for 'myname' with an absolute reference to the provide cell, e.g. 

    'Sheet Name'!$C$3.

This named cell reference can then be used in cell formulas

     =myname*A3

*snippet*

```
class RubyXL::Worksheet
  def define_name(row, column, name)
    workbook.defined_names ||= RubyXL::DefinedNames.new
    reference = "'#{sheet_name}'!#{RubyXL::Reference.ind2absref(row, column)}"
    workbook.defined_names << RubyXL::DefinedName.new({:name => name, :reference => reference})
  end
end
```