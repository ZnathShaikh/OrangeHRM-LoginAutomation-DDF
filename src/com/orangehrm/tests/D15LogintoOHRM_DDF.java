package com.orangehrm.tests;

import org.testng.annotations.Test;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.time.Duration;

import org.apache.poi.xssf.usermodel.XSSFCell;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.chrome.ChromeDriver;
import org.testng.annotations.AfterMethod;
import org.testng.annotations.DataProvider;
import org.testng.annotations.BeforeTest;
import org.testng.annotations.AfterTest;

public class D15LogintoOHRM_DDF {

	String fPath = System.getProperty("user.dir") + "/testdata/OHRMTestData.xlsx";
	File file;
	FileInputStream fis;
	FileOutputStream fos;
	XSSFWorkbook wb;
	XSSFSheet sheet;
	XSSFRow row;
	XSSFCell cell;
	int status = 1;
	String message;

	WebDriver driver;

	@Test(dataProvider = "getLoginDetails")
	public void login(String un, String ps) throws InterruptedException {
		Thread.sleep(2000);
		driver.findElement(By.xpath("//input[@placeholder='Username']")).sendKeys(un);
		driver.findElement(By.xpath("//input[@placeholder='Password']")).sendKeys(ps);
		driver.findElement(By.xpath("//button[@type='submit']")).submit();
		Thread.sleep(2000);
	}

	@AfterMethod
	public void afterMethod() {
		row = sheet.getRow(status);
		
		String expectedBehaviour = row.getCell(2).getStringCellValue();
		
		XSSFCell actualBehaviour = row.getCell(3) != null ? row.getCell(3) : row.createCell(3);
		XSSFCell testResult = row.getCell(4) != null ? row.getCell(4) : row.createCell(4);
		
		boolean isSuccess = driver.getCurrentUrl().contains("dashboard");
		String actualBehaviourText = "";
		
		try {
			if (isSuccess) {
				
				actualBehaviourText = "Reach Dashboard";
				actualBehaviour.setCellValue(actualBehaviourText);
				
				if(expectedBehaviour.equalsIgnoreCase(actualBehaviourText)) {
					testResult.setCellValue("PASS");
					}
				else {
					testResult.setCellValue("Fail(security bug)");
					}
				
				driver.findElement(By.xpath("//span[@class='oxd-userdropdown-tab']")).click();
				Thread.sleep(2000);
				driver.findElement(By.xpath("//a[normalize-space()='Logout']")).click();
				}
			
			else {
				String errorMessage = driver.findElement(By.xpath("//p[@class='oxd-text oxd-text--p oxd-alert-content-text']")).getText();
				
				if (errorMessage.equalsIgnoreCase("invalid credentials")) {
					actualBehaviourText = errorMessage;
					}	
				actualBehaviour.setCellValue(actualBehaviourText);
				
				if (expectedBehaviour.equalsIgnoreCase(actualBehaviourText)) {
					testResult.setCellValue("PASS");
					}
				else {
					testResult.setCellValue("Fail(security bug)");
					}
		
				}
			}
			catch (Exception e) {
				actualBehaviour.setCellValue("Error");
				driver.get("https://opensource-demo.orangehrmlive.com/web/index.php/auth/login");
				}
		
		
		status ++;
		
	}

	@BeforeTest
	public void beforeTest() throws IOException, InterruptedException {
		file = new File(fPath);
		fis = new FileInputStream(file);
		wb = new XSSFWorkbook(fis);
		sheet = wb.getSheetAt(0);
		fos = new FileOutputStream(file);

		driver = new ChromeDriver();
		driver.manage().window().maximize();
		driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(10));
		driver.get("https://opensource-demo.orangehrmlive.com/web/index.php/auth/login");

	}

	@DataProvider
	public Object[][] getLoginDetails() {
		int rows = sheet.getPhysicalNumberOfRows();
		String[][] loginData = new String[rows - 1][2];

		for (int i = 1; i < rows; i++) {
			row = sheet.getRow(i);
			for (int j = 0; j < 2; j++) {
				cell = row.getCell(j);
				loginData[i - 1][j] = cell.getStringCellValue();
			}

		}

		return loginData;
	}

	@AfterTest
	public void afterTest() throws IOException {
		wb.write(fos);
		wb.close();
		fis.close();
		driver.close();
	}

}
