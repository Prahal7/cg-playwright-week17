
import {test, expect} from '@playwright/test'
import excel from "exceljs"

test("flipkart", async({page, context})=>{

    await page.goto("https://www.flipkart.com/")
    await expect(page).toHaveURL("https://www.flipkart.com/");

    await page.getByRole('link', { name: 'Home', exact: true }).click()

    await page.locator('._3n8fna1co._3n8fna10j._3n8fnaod._3n8fna1._3n8fnac7._1i2djtb9._1i2djtk9._1i2djtir._1i2djtja').first().click()

    

    await page.locator('//div[text()="Price -- Low to High"]').click()

    await page.locator('//div[text()="4★ & above"]').click()

    
    const [newPage] = await Promise.all([
        page.waitForEvent('popup'),
        page.locator('(//div[@class="RGLWAk"])[5]').click()
    ]);

    await newPage.waitForLoadState();

    const titleLocator = newPage.locator('//h1[@class="v1zwn21l v1zwn26 _1psv1zeb9 _1psv1ze0"]');

    await titleLocator.waitFor();

    await expect(titleLocator).toBeVisible();

    const productTitle = await titleLocator.textContent();

    console.log(productTitle);

    expect(productTitle).toBeTruthy();

    
    const priceLocator = newPage.locator('//div[@class="v1zwn21l v1zwn20 _1psv1zeb9 _1psv1ze0"]');

    await priceLocator.waitFor();

    await expect(priceLocator).toBeVisible();

    const productPrice = await priceLocator.textContent();

    console.log(productPrice);

    expect(productPrice).toBeTruthy();




    let book = new excel.Workbook();
    await book.xlsx.readFile("C:/Users/hp/Desktop/flipkart_assessment/DDT/flipkartexcel.xlsx");
    


    let sheet = book.getWorksheet("FlipkartWorksheet");


    sheet.getRow(1).getCell(1).value = "Product Name";
    sheet.getRow(1).getCell(2).value = productTitle;

    sheet.getRow(2).getCell(1).value = "Product Price";
    sheet.getRow(2).getCell(2).value = productPrice;


    await book.xlsx.writeFile("C:/Users/hp/Desktop/flipkart_assessment/DDT/flipkartexcel.xlsx");
});