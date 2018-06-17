# 一、问题定义

## 1. 概述
  制作一个光器件查询管理程序，设计数据表结构，包括40种以上常用光器件，属性包括：名称、型号、一级类别、二级类别、价格、性能特点、产品描述、代表厂家，在界面上输入名称、型号、一级类别、二级类别、价格、代表厂家均可实现对光器件的查询，同时满足组合查询功能，并能够以类别的形式显示出查询结果，点击查询结果可获得完整的器件信息。

## 2. 问题要求
  - (1) 界面（美观大方）
  - (2) 帮助（点击帮助按钮，出现帮助文档）
  - (3) 支持批量导入功能
  - (4) 单项查询功能
  - (5) 组合查询功能（多个条件组合查询，包括与、或、非）
  - (6) 具有显示全部结果的功能
  - (7) 点击名称显示详细信息
  - (8) 结果可导出（Excel表）
  - (9) 可修改器件属性
  - (10) 可增加减少器件
  - (11) 界面上提供一个价格转换器，输入价格点击变换可从数字转成人民币大写形式（不超过一亿，小数最多保留2位）

# 二、需求分析

## 1. 功能模块划分
  - (1) 数据存储模块：实现对光器件数据的永久性存储，保证程序在再次启动时，仍然可以读取保存在文件系统中的数据。
  - (2) 数据导入模块：实现导入光器件数据的功能，分为以下两种方式：
    + 手动导入：用户通过新增光器件信息的功能，根据界面提示，手动输入光器件信息，导入一条光器件数据；
    + 批量导入：用户通过上传一个Excel文件，批量导入光器件数据。
  - (3) 数据管理模块：实现对已经导入系统中的光器件数据进行管理的功能，主要包括以下两种：
    + 修改数据：用户可以修改已有的光器件数据；
    + 删除数据：用户可以删除已有的光器件数据。
  - (4) 数据查询模块：实现对数据的查询功能，查询能力包括：
    + 单值查询：根据名称、型号、一级类别、二级类别、价格、代表厂家等属性字段，查询符合条件的数据；
    + 组合查询：通过与（and）、或（or）、非（not）三种方式，组合多个字段，查询符合条件的数据；
    + 精确查询：对任意一个字段，可以查询完全匹配查询信息的数据；
    + 模糊查询：对文本类字段，可以查询包含查询信息的数据；
    + 快速搜索：对于显示到界面上的查询结果，可以快速过滤出包含搜索信息的数据。
  - (5) 数据导出模块：实现将查询结果导出为Excel文件的功能。
  - (6) 价格转换模块：实现将人民币转换为中文大写的形式。

## 2. 开发环境与工具
  - (1) 开发语言：Java，HTML，CSS，JavaScript
  - (2) 框架技术：Spring，JQuery，Bootstrap
  - (3) 数据存储：嵌入式H2数据库
  - (4) 开发工具：IntelliJ IDEA，Maven

# 三、系统设计与实现

## 1. 系统模块概述
  - (1) 后端：系统后台，实现对数据的增加、删除、查询、修改、Excel导入导出等功能，基于Spring框架实现
  - (2) 前端：系统前台，实现与用户的交互功能，提供图形操作界面，采用Web前端开发技术（HTML，CSS，JavaScript，JQuery，Bootstrap）实现

## 2. 后端模块类设计
  - (1) ExcelBean类，用于封装Excel导入导出功能所需的必要信息。

```java
package org.ljk.od;

import org.apache.poi.xssf.usermodel.XSSFCellStyle;

public class ExcelBean implements java.io.Serializable {
    private String headTextName;//列头（标题）名
    private String propertyName;//对应字段名
    private Integer cols;//合并单元格数
    private XSSFCellStyle cellStyle;

    public ExcelBean(){

    }
    public ExcelBean(String headTextName, String propertyName){
        this.headTextName = headTextName;
        this.propertyName = propertyName;
    }

    public ExcelBean(String headTextName, String propertyName, Integer cols) {
        super();
        this.headTextName = headTextName;
        this.propertyName = propertyName;
        this.cols = cols;
    }

    public String getHeadTextName() {
        return headTextName;
    }

    public void setHeadTextName(String headTextName) {
        this.headTextName = headTextName;
    }

    public String getPropertyName() {
        return propertyName;
    }

    public void setPropertyName(String propertyName) {
        this.propertyName = propertyName;
    }

    public Integer getCols() {
        return cols;
    }

    public void setCols(Integer cols) {
        this.cols = cols;
    }

    public XSSFCellStyle getCellStyle() {
        return cellStyle;
    }

    public void setCellStyle(XSSFCellStyle cellStyle) {
        this.cellStyle = cellStyle;
    }
}

```

  - (2) ExcelUtils类：实现Excel的读取和写出功能

```java
package org.ljk.od;

import java.beans.IntrospectionException;
import java.beans.PropertyDescriptor;
import java.io.InputStream;
import java.lang.reflect.InvocationTargetException;
import java.lang.reflect.Method;
import java.math.BigDecimal;
import java.text.DecimalFormat;
import java.text.NumberFormat;
import java.text.ParseException;
import java.text.SimpleDateFormat;
import java.util.ArrayList;
import java.util.Date;
import java.util.List;
import java.util.Map;

import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.*;

public class ExcelUtils {
    private final static String excel2003L =".xls";    //2003- 版本的excel
    private final static String excel2007U =".xlsx";   //2007+ 版本的excel
    /*************************************文件上传****************************/
    public static  List<List<Object>> getListByExcel(InputStream in, String fileName) throws Exception{
        List<List<Object>> list = null;

        //创建Excel工作薄
        Workbook work = getWorkbook(in,fileName);
        if(null == work){
            throw new Exception("创建Excel工作薄为空！");
        }
        Sheet sheet = null;
        Row row = null;
        Cell cell = null;

        list = new ArrayList<>();
        //遍历Excel中所有的sheet
        for (int i = 0; i < work.getNumberOfSheets(); i++) {
            sheet = work.getSheetAt(i);
            if(sheet==null){continue;}

            //遍历当前sheet中的所有行
            for (int j = sheet.getFirstRowNum(); j < sheet.getLastRowNum(); j++) {
                row = sheet.getRow(j);
                if(row==null||row.getFirstCellNum()==j){continue;}

                //遍历所有的列
                List<Object> li = new ArrayList<>();
                for (int y = row.getFirstCellNum(); y < row.getLastCellNum(); y++) {
                    cell = row.getCell(y);
                    li.add(getCellValue(cell));
                }
                list.add(li);
            }
        }
        return list;
    }

    /**
     * 描述：根据文件后缀，自适应上传文件的版本
     * @param inStr,fileName
     * @return
     * @throws Exception
     */
    public static  Workbook getWorkbook(InputStream inStr,String fileName) throws Exception{
        Workbook wb = null;
        String fileType = fileName.substring(fileName.lastIndexOf("."));
        if(excel2003L.equals(fileType)){
            wb = new HSSFWorkbook(inStr);  //2003-
        }else if(excel2007U.equals(fileType)){
            wb = new XSSFWorkbook(inStr);  //2007+
        }else{
            throw new Exception("解析的文件格式有误！");
        }
        return wb;
    }

    /**
     * 描述：对表格中数值进行格式化
     * @param cell
     * @return
     */
    public static  Object getCellValue(Cell cell){
        Object value = null;
        DecimalFormat df = new DecimalFormat("0");  //格式化number String字符
        SimpleDateFormat sdf = new SimpleDateFormat("yyy-MM-dd");  //日期格式化
        DecimalFormat df2 = new DecimalFormat("0.00");  //格式化数字

        switch (cell.getCellType()) {
            case Cell.CELL_TYPE_STRING:
                value = cell.getRichStringCellValue().getString();
                break;
            case Cell.CELL_TYPE_NUMERIC:
                if("General".equals(cell.getCellStyle().getDataFormatString())){
                    value = df.format(cell.getNumericCellValue());
                }else if("m/d/yy".equals(cell.getCellStyle().getDataFormatString())){
                    value = sdf.format(cell.getDateCellValue());
                }else{
                    value = df2.format(cell.getNumericCellValue());
                }
                break;
            case Cell.CELL_TYPE_BOOLEAN:
                value = cell.getBooleanCellValue();
                break;
            case Cell.CELL_TYPE_BLANK:
                value = "";
                break;
            default:
                break;
        }
        return value;
    }
    /****************************************上传结束***************************************
     /**
     * 多列头创建EXCEL
     *
     * @param sheetName 工作簿名称
     * @param clazz  数据源model类型
     * @param objs   excel标题列以及对应model字段名
     * @param map  标题列行数以及cell字体样式
     * @return
     * @throws IllegalArgumentException
     * @throws IllegalAccessException
     * @throws InvocationTargetException
     * @throws ClassNotFoundException
     * @throws IntrospectionException
     * @throws ParseException
     */
    public static XSSFWorkbook createExcelFile(Class clazz, List objs, Map<Integer, List<ExcelBean>> map, String sheetName)
            throws IllegalArgumentException,IllegalAccessException, InvocationTargetException, ClassNotFoundException,
            IntrospectionException, ParseException {
        // 创建新的Excel 工作簿
        XSSFWorkbook workbook = new XSSFWorkbook();
        // 在Excel工作簿中建一工作表，其名为缺省值, 也可以指定Sheet名称
        XSSFSheet sheet = workbook.createSheet(sheetName);
        // 以下为excel的字体样式以及excel的标题与内容的创建，下面会具体分析;
        createFont(workbook);//字体样式
        createTableHeader(sheet, map);//创建标题（头）
        createTableRows(sheet, map, objs, clazz);//创建内容
        return workbook;
    }

    private static XSSFCellStyle fontStyle;
    private static XSSFCellStyle fontStyle2;

    public static void createFont(XSSFWorkbook workbook) {
        // 表头
        fontStyle = workbook.createCellStyle();
        XSSFFont font1 = workbook.createFont();
        font1.setBold(true);
        font1.setFontName("黑体");
        font1.setFontHeightInPoints((short) 14);// 设置字体大小
        fontStyle.setFont(font1);
        fontStyle.setBorderBottom(BorderStyle.THIN); // 下边框
        fontStyle.setBorderLeft(BorderStyle.THIN);// 左边框
        fontStyle.setBorderTop(BorderStyle.THIN);// 上边框
        fontStyle.setBorderRight(BorderStyle.THIN);// 右边框
        fontStyle.setAlignment(HorizontalAlignment.CENTER); // 居中
        fontStyle.setVerticalAlignment(VerticalAlignment.CENTER);
        // 内容
        fontStyle2=workbook.createCellStyle();
        XSSFFont font2 = workbook.createFont();
        font2.setFontName("宋体");
        font2.setFontHeightInPoints((short) 10);// 设置字体大小
        fontStyle2.setFont(font2);
        fontStyle2.setBorderBottom(BorderStyle.THIN); // 下边框
        fontStyle2.setBorderLeft(BorderStyle.THIN);// 左边框
        fontStyle2.setBorderTop(BorderStyle.THIN);// 上边框
        fontStyle2.setBorderRight(BorderStyle.THIN);// 右边框
        fontStyle2.setAlignment(HorizontalAlignment.CENTER); // 居中
        fontStyle2.setVerticalAlignment(VerticalAlignment.CENTER);
    }

    /**
     * 根据ExcelMapping 生成列头（多行列头）
     *
     * @param sheet
     *            工作簿
     * @param map
     *            每行每个单元格对应的列头信息
     */
    public static void createTableHeader(XSSFSheet sheet, Map<Integer, List<ExcelBean>> map) {
        int startIndex=0;//cell起始位置
        int endIndex=0;//cell终止位置

        for (Map.Entry<Integer, List<ExcelBean>> entry : map.entrySet()) {
            XSSFRow row = sheet.createRow(entry.getKey());
            List<ExcelBean> excels = entry.getValue();
            for (int x = 0; x < excels.size(); x++) {
                //合并单元格
                if(excels.get(x).getCols()>1){
                    if(x==0){
                        endIndex+=excels.get(x).getCols()-1;
                        CellRangeAddress range=new CellRangeAddress(0,0,startIndex,endIndex);
                        sheet.addMergedRegion(range);
                        startIndex+=excels.get(x).getCols();
                    }else{
                        endIndex+=excels.get(x).getCols();
                        CellRangeAddress range=new CellRangeAddress(0,0,startIndex,endIndex);
                        sheet.addMergedRegion(range);
                        startIndex+=excels.get(x).getCols();
                    }
                    XSSFCell cell = row.createCell(startIndex-excels.get(x).getCols());
                    cell.setCellValue(excels.get(x).getHeadTextName());// 设置内容
                    if (excels.get(x).getCellStyle() != null) {
                        cell.setCellStyle(excels.get(x).getCellStyle());// 设置格式
                    }
                    cell.setCellStyle(fontStyle);
                }else{

                    XSSFCell cell = row.createCell(x);
                    cell.setCellValue(excels.get(x).getHeadTextName());// 设置内容
                    if (excels.get(x).getCellStyle() != null) {
                        cell.setCellStyle(excels.get(x).getCellStyle());// 设置格式
                    }
                    cell.setCellStyle(fontStyle);
                }

            }
        }
    }

    /**
     *
     * @param sheet
     * @param map
     * @param objs
     * @param clazz
     */
    @SuppressWarnings("rawtypes")
    public static void createTableRows(XSSFSheet sheet, Map<Integer, List<ExcelBean>> map, List objs, Class clazz)
            throws IllegalArgumentException, IllegalAccessException, InvocationTargetException, IntrospectionException,
            ClassNotFoundException, ParseException {

        int rowindex = map.size();
        int maxKey = 0;
        List<ExcelBean> ems = new ArrayList<>();
        for (Map.Entry<Integer, List<ExcelBean>> entry : map.entrySet()) {
            if (entry.getKey() > maxKey) {
                maxKey = entry.getKey();
            }
        }
        ems = map.get(maxKey);

        List<Integer> widths = new ArrayList<Integer>(ems.size());
        for (Object obj : objs) {
            XSSFRow row = sheet.createRow(rowindex);
            for (int i = 0; i < ems.size(); i++) {
                ExcelBean em = (ExcelBean) ems.get(i);
                // 获得get方法
                PropertyDescriptor pd = new PropertyDescriptor(em.getPropertyName(), clazz);
                Method getMethod = pd.getReadMethod();
                Object rtn = getMethod.invoke(obj);
                String value = "";
                // 如果是日期类型 进行 转换
                if (rtn != null) {
                    if (rtn instanceof Date) {
                        value = new SimpleDateFormat("yyyy-MM-dd").format(rtn);
                    } else if(rtn instanceof BigDecimal){
                        NumberFormat nf = new DecimalFormat("#,##0.00");
                        value=nf.format(rtn);
                    } else if((rtn instanceof Integer) && (Integer.valueOf(rtn.toString())<0 )){
                        value="--";
                    }else {
                        value = rtn.toString();
                    }
                }
                XSSFCell cell = row.createCell(i);
                cell.setCellValue(value);
                cell.setCellType(XSSFCell.CELL_TYPE_STRING);
                cell.setCellStyle(fontStyle2);
                // 获得最大列宽
                int width = value.getBytes().length * 300;
                // 还未设置，设置当前
                if (widths.size() <= i) {
                    widths.add(width);
                    continue;
                }
                // 比原来大，更新数据
                if (width > widths.get(i)) {
                    widths.set(i, width);
                }
            }
            rowindex++;
        }
        // 设置列宽
        for (int index = 0; index < widths.size(); index++) {
            Integer width = widths.get(index);
            width = width < 2500 ? 2500 : width + 300;
            width = width > 10000 ? 10000 + 300 : width + 300;
            sheet.setColumnWidth(index, width);
        }
    }
}

```

  - (3) ODRepository类：基于Spring框架中的Spring Data提供的接口，实现对嵌入式H2数据库的访问。该类为一个接口类，通过继承JpaRepository接口与JpaSpecificationExecutor接口，从而由Spring Data框架自动生成常用的针对数据库进行访问的方法，因此不需要自己提供对具体方法的实现

```java
package org.ljk.od;

import org.springframework.data.jpa.repository.JpaRepository;
import org.springframework.data.jpa.repository.JpaSpecificationExecutor;
import org.springframework.stereotype.Repository;

@Repository
public interface ODRepository extends JpaRepository<OpticalDevice, Long>, JpaSpecificationExecutor<OpticalDevice> {

}
```

  - (4) OpticalDevice类：实现对光器件信息的存储

```java
package org.ljk.od;

import java.util.Objects;

import javax.persistence.Entity;
import javax.persistence.GeneratedValue;
import javax.persistence.Id;

import org.hibernate.annotations.GenericGenerator;

@Entity
public class OpticalDevice {

    @Id
    @GeneratedValue(generator = "increment")
    @GenericGenerator(name="increment", strategy = "increment")
    private Long id;
    private String name;
    private String type;
    private String firstCategory;
    private String secondCategory;
    private Double price;
    private String characteristics;
    private String describe;
    private String factory;

    public OpticalDevice() {
    }

    public OpticalDevice(String name, String type, String firstCategory, String secondCategory,
                         Double price, String characteristics, String describe, String factory) {
        this.name = name;
        this.type = type;
        this.firstCategory = firstCategory;
        this.secondCategory = secondCategory;
        this.price = price;
        this.characteristics = characteristics;
        this.describe = describe;
        this.factory = factory;
    }

    public Long getId() {
        return id;
    }

    public void setId(Long id) {
        this.id = id;
    }

    public String getName() {
        return name;
    }

    public void setName(String name) {
        this.name = name;
    }

    public String getType() {
        return type;
    }

    public void setType(String type) {
        this.type = type;
    }

    public String getFirstCategory() {
        return firstCategory;
    }

    public void setFirstCategory(String firstCategory) {
        this.firstCategory = firstCategory;
    }

    public String getSecondCategory() {
        return secondCategory;
    }

    public void setSecondCategory(String secondCategory) {
        this.secondCategory = secondCategory;
    }

    public Double getPrice() {
        return price;
    }

    public void setPrice(Double price) {
        this.price = price;
    }

    public String getCharacteristics() {
        return characteristics;
    }

    public void setCharacteristics(String characteristics) {
        this.characteristics = characteristics;
    }

    public String getDescribe() {
        return describe;
    }

    public void setDescribe(String describe) {
        this.describe = describe;
    }

    public String getFactory() {
        return factory;
    }

    public void setFactory(String factory) {
        this.factory = factory;
    }

    @Override
    public String toString() {
        return "OpticalDevice{" +
                "id=" + id +
                ", name='" + name + '\'' +
                ", type='" + type + '\'' +
                ", firstCategory='" + firstCategory + '\'' +
                ", secondCategory='" + secondCategory + '\'' +
                ", price=" + price +
                ", characteristics='" + characteristics + '\'' +
                ", describe='" + describe + '\'' +
                ", factory='" + factory + '\'' +
                '}';
    }

    @Override
    public boolean equals(Object o) {
        if (this == o) return true;
        if (o == null || getClass() != o.getClass()) return false;
        OpticalDevice that = (OpticalDevice) o;
        return Objects.equals(id, that.id) &&
                Objects.equals(name, that.name) &&
                Objects.equals(type, that.type) &&
                Objects.equals(firstCategory, that.firstCategory) &&
                Objects.equals(secondCategory, that.secondCategory) &&
                Objects.equals(price, that.price) &&
                Objects.equals(characteristics, that.characteristics) &&
                Objects.equals(describe, that.describe) &&
                Objects.equals(factory, that.factory);
    }

    @Override
    public int hashCode() {
        return Objects.hash(id, name, type, firstCategory, secondCategory, price, characteristics, describe, factory);
    }
}
```

  - (5) ODController类：基于Spring框架中的Spring MVC，实现与前端的交互，该类为系统业务逻辑的核心实现类，其中，以下方法实现了具体功能的业务逻辑：
    + ```public String saveOrUpdate(@ModelAttribute("od") OpticalDevice od)```：实现保存或更新前端上传的光器件数据信息，根据是否存在ID，区分新增数据或更新数据。
    + ```public String delete(@RequestParam("id") Long id)```：根据ID，删除相应的光器件数据
    + ```public String uploadExcel(HttpServletRequest request)```：实现接收前端上传的Excel文件
    + ```private List<OpticalDevice> getOdsByExcel(InputStream in, MultipartFile file)```：实现将Excel文件中的光器件数据批量导入系统的功能
    + ```public void downloadExcel(HttpServletResponse response)```：实现将生成的Excel文件发送至前端的功能
    + ```private XSSFWorkbook exportExcel()```：实现导出Excel文件的功能
    + ```private void innerQuery(String query)```：实现查询功能，通过对前端传入的query字符串进行解析，根据解析得到的查询条件，从系统中查询出符合条件的数据

```java
package org.ljk.od;

import java.beans.IntrospectionException;
import java.io.BufferedOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.lang.reflect.InvocationTargetException;
import java.math.BigDecimal;
import java.nio.charset.Charset;
import java.text.ParseException;
import java.text.SimpleDateFormat;
import java.util.*;

import javax.persistence.criteria.Predicate;
import javax.servlet.http.HttpServletRequest;
import javax.servlet.http.HttpServletResponse;

import com.alibaba.fastjson.JSON;
import com.alibaba.fastjson.JSONObject;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.data.jpa.domain.Specification;
import org.springframework.stereotype.Controller;
import org.springframework.ui.Model;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;
import org.springframework.web.multipart.MultipartHttpServletRequest;
import org.thymeleaf.util.StringUtils;

@Controller
public class ODController {

    private static final Logger LOG = LoggerFactory.getLogger(ODController.class);

    @Autowired
    ODRepository repository;

    private String message = "";

    private List<OpticalDevice> opticalDevices;

    private boolean isQuery = false;
    private Predicate lastPredicate;

    @RequestMapping("/")
    public String index(Model model) {
        if (!isQuery) {
            opticalDevices = repository.findAll();
        }
        model.addAttribute("ods", opticalDevices);
        model.addAttribute("od", new OpticalDevice());
        model.addAttribute("message", new String(message.getBytes(Charset.forName("UTF-8")), Charset.forName("UTF-8")));
        message = "";
        return "index";
    }

    @RequestMapping("/all")
    public String showAll() {
        isQuery = false;
        return "redirect:/";
    }

    @RequestMapping("/help")
    public String help() {
        return "help";
    }

    @RequestMapping(value = "/save", method = RequestMethod.POST)
    public String saveOrUpdate(@ModelAttribute("od") OpticalDevice od) {
        LOG.info("received od information: {}", od);
        boolean isSave = od.getId() == null;
        if (checkOd(od)) {
            if (repository.save(od).getId() == null) {
                message = (isSave ? "添加" : "更新") + "光器件信息失败";
            }
        }
        if (isQuery) {
            innerQuery();
        }
        return "redirect:/";
    }

    @RequestMapping(value = "/delete", method = RequestMethod.POST)
    public String delete(@RequestParam("id") Long id) {
        LOG.info("delete id: {}", id);
        repository.deleteById(id);
        if (isQuery) {
            innerQuery();
        }
        return "redirect:/";
    }

    @RequestMapping(value = "/query", method = RequestMethod.POST)
    public String query(@RequestParam("query") String query) {
        LOG.info("query : {}", query);
        innerQuery(query);
        return "redirect:/";
    }

    @RequestMapping(value="uploadExcel",method={RequestMethod.POST})
    public String uploadExcel(HttpServletRequest request) throws Exception {
        MultipartHttpServletRequest multipartRequest = (MultipartHttpServletRequest) request;
        MultipartFile file = multipartRequest.getFile("upfile");
        if(file.isEmpty()){
            message = "文件不存在!";
            return "redirect:/";
        }
        InputStream in = file.getInputStream();
        List<OpticalDevice> ods = getOdsByExcel(in, file);
        in.close();
        List<OpticalDevice> result = repository.saveAll(ods);
        long count = result.stream().filter(opticalDevice -> opticalDevice.getId() != null).count();
        if (count == 0) {
            message = "未导入任何数据";
        } else {
            message = "共导入" + count + "条数据";
        }
        return "redirect:/";
    }

    @RequestMapping(value = "/downloadExcel", method = RequestMethod.GET)
    @ResponseBody
    public void downloadExcel(HttpServletResponse response){
        response.reset();
        SimpleDateFormat sdf = new SimpleDateFormat("yyyy-MM-dd hh:mm:ss:ms");
        String dateStr = sdf.format(new Date());
        // 指定下载的文件名
        response.setHeader("Content-Disposition", "attachment;filename=" + dateStr + ".xlsx");
        response.setContentType("application/vnd.ms-excel;charset=UTF-8");
        response.setHeader("Pragma", "no-cache");
        response.setHeader("Cache-Control", "no-cache");
        response.setDateHeader("Expires", 0);

        XSSFWorkbook workbook=null;
        try {
            //导出Excel对象
            workbook = exportExcel();
        } catch (IllegalArgumentException | IllegalAccessException
                | InvocationTargetException | ClassNotFoundException
                | IntrospectionException | ParseException e) {
            e.printStackTrace();
        }
        if (workbook != null) {
            OutputStream output;
            try {
                output = response.getOutputStream();
                BufferedOutputStream bufferedOutPut = new BufferedOutputStream(output);
                bufferedOutPut.flush();
                workbook.write(bufferedOutPut);
                bufferedOutPut.close();
            } catch (IOException e) {
                e.printStackTrace();
            }
        }
    }

    private void innerQuery(String query) {
        final JSONObject q = JSON.parseObject(query);
        opticalDevices = repository.findAll((Specification<OpticalDevice>) (root, criteriaQuery, cb) -> {
            Set<String> usedCondition = new HashSet<>();
            Set<String> waitProcessCond = new HashSet<>(q.keySet());
            Set<String> processedCond = new HashSet<>();
            Map<String, Predicate> conditions = new LinkedHashMap<>();

            // 处理条件
            while (waitProcessCond.size() > 0) {
                waitProcessCond.forEach(conditionId -> {
                    JSONObject conditionEntity = q.getJSONObject(conditionId);
                    int type = conditionEntity.getInteger("type");
                    String op = conditionEntity.getString("op");
                    String key = conditionEntity.getString("key");
                    if (type == 1 && "like".equalsIgnoreCase(op)) {
                        conditions.put(conditionId, cb.like(
                                root.get(key).as(String.class),
                                "%" + conditionEntity.getString("value") + "%"));
                        processedCond.add(conditionId);
                    } else if (type == 1 && "=".equals(op)) {
                        conditions.put(conditionId, cb.equal(
                                root.get(key).as(String.class),
                                conditionEntity.getString("value")));
                        processedCond.add(conditionId);
                    } else if (type == 2 && "=".equals(op)) {
                        conditions.put(conditionId, cb.equal(
                                root.get(key).as(Double.class),
                                conditionEntity.getDouble("value")));
                        processedCond.add(conditionId);
                    } else if (type == 2 && "<>".equals(op)) {
                        conditions.put(conditionId, cb.notEqual(
                                root.get(key).as(Double.class),
                                conditionEntity.getDouble("value")));
                        processedCond.add(conditionId);
                    } else if (type == 2 && ">".equals(op)) {
                        conditions.put(conditionId, cb.greaterThan(
                                root.get(key).as(Double.class),
                                conditionEntity.getDouble("value")));
                        processedCond.add(conditionId);
                    } else if (type == 2 && ">=".equals(op)) {
                        conditions.put(conditionId, cb.greaterThanOrEqualTo(
                                root.get(key).as(Double.class),
                                conditionEntity.getDouble("value")));
                        processedCond.add(conditionId);
                    } else if (type == 2 && "<".equals(op)) {
                        conditions.put(conditionId, cb.lessThan(
                                root.get(key).as(Double.class),
                                conditionEntity.getDouble("value")));
                        processedCond.add(conditionId);
                    } else if (type == 2 && "<=".equals(op)) {
                        conditions.put(conditionId, cb.lessThanOrEqualTo(
                                root.get(key).as(Double.class),
                                conditionEntity.getDouble("value")));
                        processedCond.add(conditionId);
                    } else if (type == 3  && conditions.containsKey(key) && "not".equalsIgnoreCase(op)) {
                        conditions.put(conditionId, cb.not(conditions.get(key)));
                        processedCond.add(conditionId);
                        usedCondition.add(key);
                    } else if (type == 4 && conditions.containsKey(key) && "and".equalsIgnoreCase(op)) {
                        String value = conditionEntity.getString("value");
                        if (conditions.containsKey(value)) {
                            conditions.put(conditionId, cb.and(conditions.get(key), conditions.get(value)));
                            processedCond.add(conditionId);
                            usedCondition.addAll(Arrays.asList(key, value));
                        }
                    } else if (type == 4 && conditions.containsKey(key) && "or".equalsIgnoreCase(op)) {
                        String value = conditionEntity.getString("value");
                        if (conditions.containsKey(value)) {
                            conditions.put(conditionId, cb.or(conditions.get(key), conditions.get(value)));
                            processedCond.add(conditionId);
                            usedCondition.addAll(Arrays.asList(key, value));
                        }
                    }
                });
                waitProcessCond.removeAll(processedCond);
                processedCond.clear();
            }

            List<Predicate> predicates = new ArrayList<>();
            conditions.forEach((key, value) -> {
                if (!usedCondition.contains(key)) {
                    predicates.add(value);
                }
            });
            Predicate[] p = new Predicate[predicates.size()];
            Predicate predicate = cb.and(predicates.toArray(p));
            setLastPredicate(predicate);
            return predicate;
        });
        isQuery = true;
    }

    private void innerQuery() {
        opticalDevices = repository.findAll(
                (Specification<OpticalDevice>) (root, criteriaQuery, criteriaBuilder) -> lastPredicate);
    }

    private void setLastPredicate(Predicate predicate) {
        this.lastPredicate = predicate;
    }

    private List<OpticalDevice> getOdsByExcel(InputStream in, MultipartFile file) throws Exception {
        List<List<Object>> listob = ExcelUtils.getListByExcel(in,file.getOriginalFilename());
        List<OpticalDevice> ods = new ArrayList<>();
        for (List<Object> ob : listob) {
            OpticalDevice opticalDevice = new OpticalDevice();
            opticalDevice.setName(String.valueOf(ob.get(1)));
            opticalDevice.setType(String.valueOf(ob.get(2)));
            opticalDevice.setFirstCategory(String.valueOf(ob.get(3)));
            opticalDevice.setSecondCategory(String.valueOf(ob.get(4)));
            BigDecimal price = new BigDecimal(String.valueOf(ob.get(5)));
            opticalDevice.setPrice(price.setScale(2, BigDecimal.ROUND_HALF_UP).doubleValue());
            opticalDevice.setFactory(String.valueOf(ob.get(6)));
            opticalDevice.setCharacteristics(String.valueOf(ob.get(7)));
            opticalDevice.setDescribe(String.valueOf(ob.get(8)));
            if (checkOd(opticalDevice)) {
                ods.add(opticalDevice);
            } else {
                LOG.error("{} : {}", message, opticalDevice);
            }
        }
        message = "";
        LOG.info("size: {}, {}", ods.size(), ods);
        return ods;
    }

    private XSSFWorkbook exportExcel() throws IllegalArgumentException, IllegalAccessException,
            InvocationTargetException, ClassNotFoundException, IntrospectionException, ParseException {
        List<ExcelBean> ems = new ArrayList<>();
        Map<Integer,List<ExcelBean>> map = new LinkedHashMap<>();
        XSSFWorkbook book;
        ems.add(new ExcelBean("ID","id",0));
        ems.add(new ExcelBean("名称","name",0));
        ems.add(new ExcelBean("规格","type",0));
        ems.add(new ExcelBean("一级类别","firstCategory",0));
        ems.add(new ExcelBean("二级类别","secondCategory",0));
        ems.add(new ExcelBean("价格","price",0));
        ems.add(new ExcelBean("代表厂家","factory",0));
        ems.add(new ExcelBean("性能特点", "characteristics", 0));
        ems.add(new ExcelBean("产品描述", "describe", 0));
        map.put(0, ems);
        book = ExcelUtils.createExcelFile(OpticalDevice.class, opticalDevices, map, "光器件信息");
        return book;
    }

    private boolean checkOd(OpticalDevice od) {
        if (StringUtils.isEmptyOrWhitespace(od.getName())) {
            message = "器件名称不能为空";
            return false;
        }
        if (StringUtils.isEmptyOrWhitespace(od.getType())) {
            message = "规格不能为空";
            return false;
        }
        if (StringUtils.isEmptyOrWhitespace(od.getFirstCategory())) {
            message = "一级类别不能为空";
            return false;
        }
        if (StringUtils.isEmptyOrWhitespace(od.getSecondCategory())) {
            message = "二级类别不能为空";
            return false;
        }
        if (StringUtils.isEmptyOrWhitespace(od.getFactory())) {
            message = "代表厂家不能为空";
            return false;
        }
        if (StringUtils.isEmptyOrWhitespace(od.getCharacteristics())) {
            message = "性能特点不能为空";
            return false;
        }
        if (StringUtils.isEmptyOrWhitespace(od.getDescribe())) {
            message = "产品描述不能为空";
            return false;
        }
        if (od.getPrice() == null || od.getPrice() <= 0) {
            od.setPrice(0.0);
        }
        return true;
    }

}
```

  - (6) OdApplication类：程序入口，包含一个main方法，用于启动程序

```java
package org.ljk.od;

import org.springframework.boot.SpringApplication;
import org.springframework.boot.autoconfigure.SpringBootApplication;

@SpringBootApplication
public class OdApplication {

    public static void main(String[] args) {
        SpringApplication.run(OdApplication.class, args);
    }
}
```

## 3. 前端模块设计与实现

  - (1) 前端基于Web前端技术实现，GUI界面代码不在此处进行展示。前端主要实现了与用户的交互功能，用户可通过图形界面，完成新增数据、修改数据、删除数据、查询数据、导出Excel、上传Excel、人民币转换等功能。前端实现主要包含两个关键方面，一是实现动态添加、删除查询条件，从而实现组合条件查询的功能；二是人民币转换功能。实现的JavaScript代码如下。
  - (2) 查询功能：可以动态的增加或删除条件，从而实现组合条件查询功能。

```javascript
    var query = {};
    var conditionId = 0;
    var $queryForm = $("#queryForm");
    var prefixLen = "condition_".length;

    function refreshQuery() {
        $queryForm.find(".single_str").each(function () {
            var id = $(this).attr("id");
            var key = $(this).find("select[name='key'] option:selected").val();
            var op = $(this).find("select[name='op'] option:selected").val();
            var value = $(this).find("input[name='value']").val();
            query[id].key = key;
            query[id].op = op;
            query[id].value = value;
        });

        $queryForm.find(".single_num").each(function () {
            var id = $(this).attr("id");
            var key = $(this).find("select[name='key'] option:selected").val();
            var op = $(this).find("select[name='op'] option:selected").val();
            var value = $(this).find("input[name='value']").val();
            query[id].key = key;
            query[id].op = op;
            query[id].value = value;
        });

        $queryForm.find(".not_query").each(function () {
            var id = $(this).attr("id");
            var key = $(this).find("select[name='key'] option:selected").val();
            var op = $(this).find("input[name='op']").val();
            query[id].key = key;
            query[id].op = op;
        });

        $queryForm.find(".complex_query").each(function () {
            var id = $(this).attr("id");
            var key = $(this).find("select[name='key'] option:selected").val();
            var op = $(this).find("select[name='op'] option:selected").val();
            var value = $(this).find("select[name='value'] option:selected").val();
            query[id].key = key;
            query[id].op = op;
            query[id].value = value;
        });
    }

    function hasRef(id) {
        refreshQuery();
        for (var k in query) {
            if (query[k].key == id || query[k].value == id) {
                return true;
            }
        }
        return false;
    }

    function deleteCondition(btn) {
        var $queryDiv = $(btn).parent().parent();
        var id = $queryDiv.attr("id");
        if (hasRef(id)) {
            console.log("cannot delete query item: " + id);
            alert("条件" + id.substr(prefixLen) + "当前被其他条件引用，无法删除");
        } else {
            console.log("delete query item: " + id);
            $queryDiv.remove();
            delete query[id];
            refresh();
        }
        console.log(query);
        return false;
    }

    function refreshNotQueryOption() {
        var $notQuerySelectKey = $queryForm.find(".not_query select[name='key']");
        var selectedOptionMap = {};
        $notQuerySelectKey.each(function () {
            selectedOptionMap[$(this).parent().parent().attr("id")] = $(this).find("option:selected").val();
        });
        // console.log(selectedOptionMap);
        $notQuerySelectKey.find("option").remove();
        var existList = [];
        $notQuerySelectKey.append(
            '<option value="">请选择条件</option>'
        );
        for (var k in query) {
            $notQuerySelectKey.each(function () {
                if ($(this).parent().parent().attr("id") != k) {
                    $(this).append(
                        '<option value="' + k + '">条件' + k.substr(prefixLen) + '</option>'
                    );
                }
            });
            existList.push(k);
        }
        $notQuerySelectKey.each(function () {
            var id = $(this).parent().parent().attr("id");
            var selected = selectedOptionMap[id];
            if ($.inArray(selected, existList) >= 0) {
                $(this).find("option[value='" + selected + "']").attr("selected", "selected");
            } else {
                $(this).find("option:eq(0)").attr("selected", "selected");
            }
        })
    }

    function refreshComplexQueryOption(sname) {
        var $notQuerySelectKey = $queryForm.find(".complex_query select[name='" + sname + "']");
        var selectedOptionMap = {};
        $notQuerySelectKey.each(function () {
            selectedOptionMap[$(this).parent().parent().attr("id")] = $(this).find("option:selected").val();
        });
        // console.log(selectedOptionMap);
        $notQuerySelectKey.find("option").remove();
        var existList = [];
        $notQuerySelectKey.append(
            '<option value="">请选择条件</option>'
        );
        for (var k in query) {
            $notQuerySelectKey.each(function () {
                if ($(this).parent().parent().attr("id") != k) {
                    $(this).append(
                        '<option value="' + k + '">条件' + k.substr(prefixLen) + '</option>'
                    );
                }
            });
            existList.push(k);
        }
        $notQuerySelectKey.each(function () {
            var id = $(this).parent().parent().attr("id");
            var selected = selectedOptionMap[id];
            if ($.inArray(selected, existList) >= 0) {
                $(this).find("option[value='" + selected + "']").attr("selected", "selected");
            } else {
                $(this).find("option:eq(0)").attr("selected", "selected");
            }
        })
    }
    
    function appendSingleStrQuery() {
        conditionId += 1;
        $queryForm.append(
            '<div id="condition_' + conditionId + '" class="form-group single_str query_div">' +
            '    <label class="col-md-2 control-label">条件' + conditionId + '</label>' +
            '    <div class="col-md-3">' +
            '        <select name="key" title="字段" class="form-control">' +
            '            <option value="name" selected="selected">名称</option>' +
            '            <option value="type">规格</option>' +
            '            <option value="firstCategory">一级类别</option>' +
            '            <option value="secondCategory">二级类别</option>' +
            '            <option value="factory">厂家</option>' +
            '        </select>' +
            '    </div>' +
            '    <div class="col-md-3">' +
            '        <select name="op" title="操作" class="form-control">' +
            '            <option value="like" selected="selected">包含</option>' +
            '            <option value="=">等于</option>' +
            '        </select>' +
            '    </div>' +
            '    <div class="col-md-3">' +
            '        <input type="text" class="form-control" name="value" placeholder="请输入字符串"/>' +
            '    </div>' +
            '    <div class="col-md-1" style="text-align: left">' +
            '        <button class="close delete_query_item" onclick="return deleteCondition(this);">&times;</button>' +
            '    </div>' +
            '</div>'
        );
        var k = 'condition_' + conditionId;
        query[k] = {
            'key': $queryForm.find("div[id='" + k + "'] select[name='key'] option:selected").val(),
            'op': $queryForm.find("div[id='" + k + "'] select[name='op'] option:selected").val(),
            'value': $queryForm.find("div[id='" + k + "'] input[name='value']").val(),
            'type': 1
        };
        console.log(query);
    }

    function appendSingleNumQuery() {
        conditionId += 1;
        $queryForm.append(
            '<div id="condition_' + conditionId + '" class="form-group single_num query_div">' +
            '    <label class="col-md-2 control-label">条件' + conditionId + '</label>' +
            '        <div class="col-md-3">' +
            '            <select name="key" title="字段" class="form-control">' +
            '                <option value="price" selected="selected">价格</option>' +
            '            </select>' +
            '        </div>' +
            '        <div class="col-md-3">' +
            '            <select name="op" title="操作" class="form-control">' +
            '                <option value="=">=</option>' +
            '                <option value="<>">!=</option>' +
            '                <option value=">">&gt;</option>' +
            '                <option value=">=">&gt;=</option>' +
            '                <option value="<">&lt;</option>' +
            '                <option value="<=">&lt;=</option>' +
            '            </select>' +
            '        </div>' +
            '        <div class="col-md-3">' +
            '            <input type="number" class="form-control" name="value" placeholder="请输入数值"/>' +
            '        </div>' +
            '        <div class="col-md-1" style="text-align: left">' +
            '            <button class="close delete_query_item" onclick="return deleteCondition(this);">&times;</button>' +
            '        </div>' +
            '</div>'
        );
        var k = 'condition_' + conditionId;
        query[k] = {
            'key': $queryForm.find("div[id='" + k + "'] select[name='key'] option:selected").val(),
            'op': $queryForm.find("div[id='" + k + "'] select[name='op'] option:selected").val(),
            'value': $queryForm.find("div[id='" + k + "'] input[name='value']").val(),
            'type': 2
        };
        console.log(query);
    }

    function appendNotQuery() {
        conditionId += 1;
        $queryForm.append(
            '<div id="condition_' + conditionId + '" class="form-group not_query query_div">' +
            '    <label class="col-md-2 control-label">条件' + conditionId + '</label>' +
            '    <div class="col-md-3" style="text-align: right">' +
            '        <button class="btn btn-warning" disabled="disabled" style="color: #000000;"><b>NOT</b></button>' +
            '    </div>' +
            '    <input type="hidden" name="op" value="not"/>' +
            '    <div class="col-md-6">' +
            '        <select name="key" title="条件" class="form-control">' +
            '            <option value="">请选择条件</option>' +
            '        </select>' +
            '    </div>' +
            '    <div class="col-md-1" style="text-align: left">' +
            '        <button class="close delete_query_item" onclick="return deleteCondition(this);">&times;</button>' +
            '    </div>' +
            '</div>'
        );
        var k = 'condition_' + conditionId;
        query[k] = {
            'key': $queryForm.find("div[id='" + k + "'] select[name='key'] option:selected").val(),
            'op': $queryForm.find("div[id='" + k + "'] input[name='op']").val(),
            'type': 3
        };
        console.log(query);
    }

    function appendComplexQuery() {
        conditionId += 1;
        $queryForm.append(
            '<div id="condition_' + conditionId + '" class="form-group complex_query query_div">' +
            '    <label class="col-md-2 control-label">条件' + conditionId + '</label>' +
            '    <div class="col-md-3">' +
            '        <select name="key" title="条件" class="form-control">' +
            '            <option value="">请选择条件</option>' +
            '        </select>' +
            '    </div>' +
            '    <div class="col-md-3">' +
            '        <select name="op" title="操作" class="form-control">' +
            '            <option value="and">and</option>' +
            '            <option value="or">or</option>' +
            '        </select>' +
            '    </div>' +
            '    <div class="col-md-3">' +
            '        <select name="value" title="条件" class="form-control">' +
            '            <option value="">请选择条件</option>' +
            '            </select>' +
            '    </div>' +
            '    <div class="col-md-1" style="text-align: left">' +
            '        <button class="close delete_query_item" onclick="return deleteCondition(this);">&times;</button>' +
            '    </div>' +
            '</div>'
        );
        var k = 'condition_' + conditionId;
        query[k] = {
            'key': $queryForm.find("div[id='" + k + "'] select[name='key'] option:selected").val(),
            'op': $queryForm.find("div[id='" + k + "'] select[name='op'] option:selected").val(),
            'value': $queryForm.find("div[id='" + k + "'] select[name='value'] option:selected").val(),
            'type': 4
        };
        console.log(query);
    }

    function refresh() {
        refreshQuery();
        refreshNotQueryOption();
        refreshComplexQueryOption('key');
        refreshComplexQueryOption('value');
    }

    $(function () {
        $("#queryBtn").on("click", function () {
            query = {};
            conditionId = 0;
            $("#queryForm div").remove();
            $("#queryModal").modal({
                backdrop: false,
                keyboard: false
            });
        });

        $("#singleStrQuery").on("click", function () {
            appendSingleStrQuery();
            refresh();
        });

        $("#singleNumQuery").on("click", function () {
            appendSingleNumQuery();
            refresh();
        });

        $("#notQuery").on("click", function () {
            appendNotQuery();
            refresh();
        });

        $("#complexQuery").on("click", function () {
            appendComplexQuery();
            refresh();
        });

        $("#submitQuery").on("click", function () {
            refresh();
            console.log("submit: ");
            console.log(query);
            if (!checkQuery()) {
                alert("条件的值不能为空，请检查后重新提交");
                return false;
            }
            var action = $queryForm.attr("action");
            // 创建一个 form
            var form = document.createElement("form");
            // 添加到 body 中
            document.body.appendChild(form);
            // 创建一个输入
            var input = document.createElement("input");
            // 设置相应参数
            input.type = "text";
            input.name = "query";
            input.value = JSON.stringify(query);
            console.log(input.value);
            // 将该输入框插入到 form 中
            form.appendChild(input);

            // form 的提交方式
            form.method = "POST";
            // form 提交路径
            form.action = action;

            // 对该 form 执行提交
            form.submit();
            // 删除该 form
            document.body.removeChild(form);
        })
    });

    function checkQuery() {
        for (var k in query) {
            if (query[k].type == 3) {
                if (query[k].key == null || query[k].key == ""
                    || query[k].op == null || query[k].op == "") {
                    return false;
                }
            } else {
                if (query[k].key == null || query[k].key == ""
                    || query[k].value == null || query[k].value == ""
                    || query[k].op == null || query[k].op == "") {
                    return false;
                }
            }
        }
        return true;
    }
```

  - (3) 人民币转换：实现动态地将输入的人民币转换为中文大写的功能（用户不需要点击转换按钮，输入后即可实时看到转换为的数据）

```javascript
    /** 数字金额大写转换(可以处理整数,小数,负数) */
    function toChineseCurrency(n) {
        var fraction = ['角', '分'];
        var digit = ['零', '壹', '贰', '叁', '肆', '伍', '陆', '柒', '捌', '玖'];
        var unit = [ ['元', '万', '亿'], ['', '拾', '佰', '仟']  ];
        var head = n < 0? '欠': '';
        n = Math.abs(n);

        var s = '';

        for (var i = 0; i < fraction.length; i++)
        {
            s += (digit[Math.floor(n * 10 * Math.pow(10, i)) % 10] + fraction[i]).replace(/零./, '');
        }
        s = s || '整';
        n = Math.floor(n);

        for (var i = 0; i < unit[0].length && n > 0; i++)
        {
            var p = '';
            for (var j = 0; j < unit[1].length && n > 0; j++)
            {
                p = digit[n % 10] + unit[1][j] + p;
                n = Math.floor(n / 10);
            }
            s = p.replace(/(零.)*零$/, '').replace(/^$/, '零')  + unit[0][i] + s;
        }
        return head + s.replace(/(零.)*零元/, '元').replace(/(零.)+/g, '零').replace(/^整$/, '零元整');
    }

    $(function () {
        $("#currencyBtn").on("click", function () {
            $("#currencyForm")[0].reset();
            $("#currencyModal").modal({
                backdrop: true,
                keyboard: true
            });
            $("#chinese_currency").text(toChineseCurrency($(this).val()));
        });

        $("#currency").bind("input propertychange", function () {
            $("#chinese_currency").text(toChineseCurrency($(this).val()));
        })
    })
```

# 四、用户手册

### 1. 主界面

![主界面](https://github.com/corkili/od/raw/master/readme/01_index.png)

### 2. 添加新器件

  - 点击```添加新器件```按钮，弹出表单
  
  ![新建表单](https://github.com/corkili/od/raw/master/readme/02_add.png)

  - 在表单中输入所有信息后，点击```提交```按钮即可提交
    + 所有项都必须填写，否则添加失败
    + 价格比如填写正数

### 3. 批量导入

  - 点击```批量导入```按钮，弹出对话框
  
  ![批量导入](https://github.com/corkili/od/raw/master/readme/03_batch.png)

  - 选择一个excel文件后，点击```导入```按钮即可
    + 必须选择一个excel文件，才能点击导入
    + 文件以```.xls```或```.xlsx```结尾
    + 文件内容：必须按照下图所示的列顺序填写

    ![文件内容](https://github.com/corkili/od/raw/master/readme/04_excel.png)

### 4. 导出Excel文件

  - 点击```导出Excel文件```按钮，即可下载一个包含当前查询结果的Excel文件

### 5. 编辑光器件信息

  - 点击列表中的```编辑```按钮，弹出编辑信息表单
  
  ![编辑](https://github.com/corkili/od/raw/master/readme/05_edit.png)

  - 在编辑信息表单中修改信息后，点击提交按钮即可
    + 编辑信息表单同添加新器件的表单
    + 编辑信息的验证要求同添加新器件

### 6. 删除光器件信息

  - 点击列表中的```删除```按钮，确认后即可删除相应光器件信息

### 7. 查询功能

  - 点击```查询```按钮，弹出查询对话框
  
  ![查询](https://github.com/corkili/od/raw/master/readme/06_query_init.png)

  - 点击相应的按钮，可以添加查询条件
  
  ![查询条件](https://github.com/corkili/od/raw/master/readme/07_query_condition.png)

    + ```文本```：用于查询一个文本类型的字段，如条件1
      * 第一个选择框用于选择需要查询的字段名，包括“名称”，“规格”，“一级类别”，“二级类别”，“代表厂商”；第二个
      * 第二个选择框用于选择匹配规则，包括“包含”（模糊查询），“等于”（精确匹配）
      * 第三个输入框用于输入一个文本字符串

    + ```数值```：用于查询一个数值类型的字段，如条件2
      * 第一个选择框用于选择需要查询的字段名，包括“价格”
      * 第二个选择框用于选择匹配规则，包括“=”（等于），“!=”（不等于），“>”（大于），“>=”（大于或等于），“<”（小于），“<=”（小于或等于）
      * 第三个输入框用于输入一个数值

    + ```“非”(NOT)```：用于将一个条件取反，如条件3
      * 选择框用于选择一个已有的条件（不能选择自身）

    + ```复合```：用于取两个条件的“与”和“或”，如条件4
      * 第一个选择框和第三个选择框用于选择一个现有的条件，可以相同，但不能选择自身
      * 第二个选择框用于选择复合规则，包括“and”（与），“or”（或）

  - 查询规则：
    + 1) 默认的```主查询规则```为所有条件的“与”，即```主查询规则```为```条件1 and 条件2 and ... and 条件n```
    + 2) 若“条件X”在另一个“条件Y”中被引用，则“条件X”从```主查询规则```中去除

  - 注意事项：
    + 已有条件可以通过```X```按钮删除
    + 若“条件X”在另一个“条件Y”中被引用，则“条件X”不能被删除
    + 系统会缓存最后一次查询规则，在一次查询后，若进行```添加```、```删除```、```编辑```等操作后，系统会使用最后一次查询规则再次查询并显示到页面中
    + 若需要再次显示全部信息，可点击```显示全部信息```按钮

### 8. 搜索

  - 搜索功能不同于查询功能
    + 查询功能用于从系统中查询数据并显示到页面
    + 搜索功能用于在页面中搜索内容
  - 搜索功能只需要在```搜索框```中输入内容，即可从结果列表中过滤出包含输入内容的条目

### 9. 人民币转换器

  - 点击```人民币转换器```按钮，打开一个对话框
  
  ![人民币转换器](https://github.com/corkili/od/raw/master/readme/08_rmb.png)
  - 在对话框的```金额```中输入相应的数字，即可实时的看到转换后的大写表达式
