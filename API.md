## 导出Excel

导出 Excel 相关的 API 都在 ExcelWriter 类,可以方便的自定义列顺序,列名称,列样式等。

```java
    @Test
    public void test_export_xls() throws IOException {
        Workbook workbook = ExcelWriter.create(ExcelType.XLS)
                .sheetName("商品数据")
                .sheetHeader("--2月份商品数据--")
                .write(products, Product.class);

        File file = new File(productFile_XLS);
        OutputStream outputStream = new FileOutputStream(file);
        workbook.write(outputStream);
        outputStream.close();

    }
```

上面代码指定导出一个 Excel ，并且 指定 sheetName 和 sheetHeader 。
导出的java pojo 为 `Product`，我们可以使用 `@ExcelColumnName` 注解指定导出的细节:

```java
@Data
@AllArgsConstructor
@NoArgsConstructor
public class Product {

    @ExcelColumn(columnName = "id", index = 10)
    private Integer id;

    @ExcelColumn(columnName = "价格", index = 20, centToYuan = true, suffix = " 元", columnNameCellStyleHandler =
            YellowBgCellStyleHandler.class)
    private Long price;

    @ExcelColumn(columnName = "创建日期", index = 60, columnNameCellStyleHandler = GreyBgCellStyleHandler.class)
    private OffsetDateTime created;

    @ExcelColumn(columnName = "名称", index = 40)
    private String name;

    @ExcelColumn(columnName = "是否是新品", index = 41, trueToStr = "新品", falseToStr = "非新品")
    private Boolean isNew;

    @ExcelColumn(columnName = "订单状态", index = 50, enumKey = "name", prefix = "状态: ", cellStyleHandler =
            RedFontCellStyleHandler.class)
    private StateEnum stateEnum;

    @ExcelColumn(columnName = "状态变更日期", index = 55)
    private LocalDateTime updateTime;

    @ExcelColumn(columnName = "备注", index = 70, writeConverter = MyConverter.class)
    private String other;

}
```
先来看一下导出效果：

![3DWpTO.png](https://s2.ax1x.com/2020/02/28/3DWpTO.png)

### Excel模版导出

有时候我们做导出Excel操作时，需要有个模版，Easy-Excel 也支持模版导出的功能

```java
    @Test
    public void test_export_employee_template() throws IOException {
        Workbook workbook = ExcelWriter.create(ExcelType.XLSX)
                .sheetName("员工模板表")
                .sheetHeader("--员工数据--")
                .activeSheet(0)
                .writeTemplate(Employee.class);

        File file = new File(employeeTemplate_XLSX);
        OutputStream outputStream = new FileOutputStream(file);
        workbook.write(outputStream);
        outputStream.close();

    }
```
Employee pojo 需要添加模版导出的注解
```java
@Data
@AllArgsConstructor
@NoArgsConstructor
public class Employee {

    @ExcelColumn(index = 10, columnName = "ID")
    private Long id;
    @ExcelColumn(index = 20, columnName = "名称", readConverter = MyReadConverter.class)
    private String name;
    @ExcelColumn(index = 15, columnName = "年龄")
    private Integer age;
    @ExcelColumn(index = 30, columnName = "工资", yuanToCent = true, suffix = " 元")
    private Long salary;
    @ExcelColumn(index = 40, columnName = "性别", enumKey = "name")
    private Gender gender;
    @ExcelColumn(index = 50, columnName = "生日")
    private OffsetDateTime birthday;
    @ExcelColumn(index = 60, columnName = "是否离职", strToTrue = "是", strToFalse = "否")
    private Boolean isDown;
}
```


模版导出效果：

![3c1sOA.png](https://s2.ax1x.com/2020/03/01/3c1sOA.png)

## Excel 导入

Excel 导入 操作也是使用 @ExcelColumnName 注解，看下面这个导入示例：

现在我们有张Excel表格
![3D4YnI.png](https://s2.ax1x.com/2020/02/28/3D4YnI.png)
要对它进行导入，需要用到 ExcelReader 的相关方法

```java
    @Test
    public void test_import_xls() throws FileNotFoundException {
        InputStream fileInputStream = new FileInputStream(employeeFile_Xls);
        List<Employee> employees = ExcelReader
                .read(fileInputStream, ExcelType.XLS)
                .columnNameRowNum(1)
                .toPojo(Employee.class);
        Assert.assertNotNull(employees);
    }
```
需要注意的是，如果我们Excel 有表格头即 SheetHeader ，需要跳过这一行，使用 `columnNameRowNum(1)` 进行`columnName`的行数。


