package com.example.model;



import lombok.AllArgsConstructor;
import lombok.Data;
import lombok.NoArgsConstructor;

import java.math.BigDecimal;
import java.time.LocalDate;

import cn.hutool.core.annotation.Alias;


/**
 * 强茂交期数据属性，对应 Excel 采购未交明细列。
 */
@Data
@NoArgsConstructor
@AllArgsConstructor
public class NewDaer extends BaseOrder {

    @Alias("Cust Po")
    private String orderNo;

    @Alias("Part No")
    private String materialNo;

    @Alias("Order Qty")
    private BigDecimal unfinishedQuantity;

    @Alias("L Request D")
    private LocalDate expectedArrivalDate;

    @Alias("RSD")
    private LocalDate latestDeliveryDate;

    @Alias("Remark")
    private String remarks;

    @Alias("已進數量")
    private BigDecimal completedQuantity;

    @Alias("數量")
    private BigDecimal orderQuantity;

    @Alias("Unit Price")
    private BigDecimal orderTaxIncludedUnitPrice;

    @Alias("Order Amt")
    private BigDecimal unfinishedAmount;

}