package com.saeanyang.management;

import org.junit.jupiter.api.Test;
import org.springframework.boot.test.context.SpringBootTest;

// 테스트에서는 컴퓨터를 훑는 경로 자동 찾기를 끈다
@SpringBootTest(properties = "bulletin.auto-detect.enabled=false")
class ChurchManagementApplicationTests {

	@Test
	void contextLoads() {
	}

}
